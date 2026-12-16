"""Strict, transaction-like insertion in a closed DOCX via desktop MathType and Word."""
from __future__ import annotations

import contextlib
import ctypes as c
from ctypes import wintypes as w
import hashlib
import json
import os
from pathlib import Path
import queue
import re
import subprocess
import tempfile
import threading
import time
import xml.etree.ElementTree as ET
import zipfile

from . import desktop_focus, __version__
from . import ui_paste as ui

U, K = ui.user32, ui.kernel32
K.CreateMutexW.restype = K.CreateFileW.restype = w.HANDLE
K.CloseHandle.argtypes = K.ReleaseMutex.argtypes = [w.HANDLE]
K.WaitForSingleObject.argtypes = [w.HANDLE, w.DWORD]
K.CreateFileW.argtypes = [w.LPCWSTR, w.DWORD, w.DWORD, c.c_void_p, w.DWORD, w.DWORD, w.HANDLE]
U.GetClipboardSequenceNumber.restype = w.DWORD
U.WindowFromPoint.argtypes = [w.POINT]
U.WindowFromPoint.restype = w.HWND
U.GetAncestor.argtypes = [w.HWND,w.UINT]
U.GetAncestor.restype = w.HWND
U.PostMessageW.argtypes = [w.HWND,w.UINT,w.WPARAM,w.LPARAM]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
TOOL = {
    'name': 'mathtype_insert_at_marker',
    'description': ('Replace exactly one literal main-story marker in a closed DOCX. '
                    'Uses interactive desktop MathType and Microsoft Word, clipboard and mouse. '
                    'Requires a new output path. Auto-wraps bare algebra in math mode. Verifies Equation.DSMT4 and MathML after reopening.'),
    'inputSchema': {'type':'object', 'additionalProperties':False,
                    'properties':{k:{'type':'string','minLength':1}
                                  for k in ('input_docx','output_docx','marker','latex')},
                    'required':['input_docx','output_docx','marker','latex']},
}


@contextlib.contextmanager
def clipboard_lock():
    mutex = K.CreateMutexW(None, False, r'Local\mcp-mathtype.clipboard')
    if not mutex:
        raise c.WinError()
    try:
        if K.WaitForSingleObject(mutex, 3000) not in (0, 128):
            raise RuntimeError('MathType clipboard busy; retry after the active operation')
        try:
            yield
        finally:
            K.ReleaseMutex(mutex)
    finally:
        K.CloseHandle(mutex)


def paths(input_docx, output_docx):
    src, out = Path(input_docx), Path(output_docx)
    for p in (src, out):
        if not p.is_absolute() or p.suffix.lower() != '.docx' or ':' in str(p)[2:]:
            raise ValueError('Use absolute .docx paths without alternate streams')
    src = src.resolve(strict=True)
    out = out.parent.resolve(strict=True) / out.name
    if src == out or (out.exists() and src.samefile(out)):
        raise ValueError('Input and output must be different files')
    if os.path.lexists(out):
        raise FileExistsError('Output exists; refusing to overwrite')
    return src, out


@contextlib.contextmanager
def read_lock(src):
    # Refuse active writers and block changes until the checked copy is published.
    handle = K.CreateFileW(str(src), 0x80000000, 1, None, 3, 0, None)
    if handle == c.c_void_p(-1).value:
        raise OSError('Cannot lock input for reading; save and close it in WPS/Word first')
    try:
        yield
    finally:
        K.CloseHandle(handle)


def body_map(doc):
    """Map just main-story text and object positions, ignoring preview shapes."""
    with zipfile.ZipFile(doc) as z:
        body = ET.fromstring(z.read('word/document.xml')).find(W+'body')
    objects = []

    def walk(node):
        if node.tag in (W+'txbxContent', W+'del', W+'moveFrom'):
            return
        if node.tag == W+'t':
            yield node.text or ''
        elif node.tag == W+'object':
            objects.append(node)
            yield '\x01'
        elif node.tag in (W+'br', W+'tab', W+'drawing', W+'pict'):
            yield '\x00'
        else:
            for child in node:
                yield from walk(child)
            if node.tag == W+'p':
                yield '\n'

    return ''.join(walk(body)), objects


def check_marker(doc, marker):
    if not isinstance(marker, str) or not marker.strip() or len(marker) > 120 or any(ord(ch)<32 for ch in marker):
        raise ValueError('Expected a printable single-line marker of 1..120 characters')
    text, _ = body_map(doc)
    count = len(re.findall('(?='+re.escape(marker)+')', text))
    if count != 1:
        raise ValueError(f'Expected exactly one main-story marker, found {count}')
    return text


def check_saved_package(doc, original, marker):
    text, objects = body_map(doc)
    prefix, suffix = original.split(marker, 1)
    if text != prefix + '\x01' + suffix:
        raise ValueError('Saved main story differs outside the exact marker range')
    obj = objects[prefix.count('\x01')]
    ole = obj.find('.//{urn:schemas-microsoft-com:office:office}OLEObject')
    if ole is None or ole.get('Type') != 'Embed' or ole.get('ProgID') != 'Equation.DSMT4':
        raise ValueError('Missing embedded Equation.DSMT4 at the original marker')
    rel_id = ole.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    with zipfile.ZipFile(doc) as z:
        rels = ET.fromstring(z.read('word/_rels/document.xml.rels'))
        refs = [rel for rel in rels if rel_id and rel.get('Id') == rel_id]
        if len(refs) != 1 or refs[0].get('TargetMode') == 'External' or \
                not refs[0].get('Type', '').endswith('/oleObject'):
            raise ValueError('No local OLE relationship at the target')
        part = refs[0].get('Target','')
        if not re.fullmatch(r'embeddings/[^/\\]+\.bin',part):
            raise ValueError('Unexpected OLE target part')
        native = z.read('word/'+part)
        if not native.startswith(bytes.fromhex('D0CF11E0A1B11AE1')) or \
                'Equation Native'.encode('utf-16le') not in native:
            raise ValueError('Missing native equation data')
        if z.testzip() is not None:
            raise ValueError('Bad DOCX after Word save')
    return part


def wait_for(fn, seconds, message):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        result = fn()
        if result:
            return result
        time.sleep(.12)
    raise TimeoutError(message)


def editors():
    return {v['hwnd'] for v in ui._mathtype_windows() if v['class']=='EQNWINCLASS'}


def window_process(hwnd):
    pid = w.DWORD()
    U.GetWindowThreadProcessId(hwnd, c.byref(pid))
    K.OpenProcess.restype = w.HANDLE
    proc = K.OpenProcess(0x1000, False, pid)
    if not proc:
        raise c.WinError()
    try:
        buf, size = c.create_unicode_buffer(2048), w.DWORD(2048)
        if not K.QueryFullProcessImageNameW(w.HANDLE(proc), 0, buf, c.byref(size)):
            raise c.WinError()
        return pid.value, Path(buf.value)
    finally:
        K.CloseHandle(proc)


def check_word_prompt():
    for item in ui._visible_windows():
        if item['class'] != 'NUIDialog' or item['title'] not in (
                '接受许可协议', 'Accept the license agreement', 'Accept the License Agreement'):
            continue
        pid, app = window_process(item['hwnd'])
        if app.name.lower() == 'winword.exe':
            raise RuntimeError(f"Word PID {pid}: {item['title']}. User action required in Word.")


def new_editor(before):
    new = editors() - before
    if len(new)>1:
        raise RuntimeError('Ambiguous new MathType windows')
    if new:
        hwnd = new.pop()
        _, app = window_process(hwnd)
        if app.resolve() != ui.MATHTYPE_EXE.resolve():
            raise RuntimeError('Unexpected editor executable')
        return hwnd


def focus_editor(hwnd, state):
    pid, exe = window_process(hwnd)
    if exe.resolve() != ui.MATHTYPE_EXE.resolve():
        raise RuntimeError('Unexpected MathType process')
    method = desktop_focus.activate(hwnd, lambda: hwnd in editors() and
                                    window_process(hwnd) == (pid, exe))
    state['focus'].append('mathtype:' + method)


def key(hwnd, code):
    if (hwnd not in editors() or not desktop_focus.idle_buttons()
            or U.GetForegroundWindow() != hwnd):
        raise RuntimeError('MathType focus lost; no keys sent')
    ui._hotkey(ui.VK_CONTROL, code)


def close_editor(hwnd, scratch=False):
    if hwnd not in editors():
        return
    U.PostMessageW(hwnd,0x10,0,0)
    def closed():
        if not U.IsWindow(hwnd):
            return True
        if scratch:
            for wnd in ui._visible_windows():
                if wnd['class']=='#32770' and wnd['title']=='MathType' and U.GetWindow(wnd['hwnd'],4)==hwnd:
                    no=U.GetDlgItem(wnd['hwnd'],7)
                    if no and ui._window_title(no) in ('否(&N)','&No','No'):
                        U.PostMessageW(no,0xF5,0,0)
    wait_for(closed,5,'MathType editor did not close')


def read_mathml(hwnd):
    key(hwnd,ui.VK_A)
    seq = U.GetClipboardSequenceNumber()
    key(hwnd,ui.VK_C)
    def copied():
        fs = {x['name']:x['id'] for x in ui._clipboard_formats()}
        if U.GetClipboardSequenceNumber()!=seq and {'MathType EF','Embed Source','MathML'} <= fs.keys():
            return fs['MathML']
    fmt = wait_for(copied,10,'Fresh MathType OLE and MathML not found on clipboard')
    ui._open_clipboard()
    try:
        obj = U.GetClipboardData(fmt)
        n = K.GlobalSize(obj) if obj else 0
        if not 0 < n < 8_000_000:
            raise ValueError('Invalid MathML size')
        ptr = K.GlobalLock(obj)
        if not ptr:
            raise c.WinError()
        try:
            raw = c.string_at(ptr,n-n%2).decode('utf-16le').split('\0',1)[0]
        finally:
            K.GlobalUnlock(obj)
        sequence = U.GetClipboardSequenceNumber()
    finally:
        U.CloseClipboard()
    tree = ET.fromstring(raw)
    for el in tree.iter():
        el.tag = el.tag.split('}')[-1]
        el.text = (el.text or '').strip()
        el.tail = ''
    root = tree.find('./semantics')
    if root is None or not len(root) or not ''.join(root[0].itertext()).strip() or root.find('.//merror') is not None:
        raise ValueError('Empty or invalid MathType expression')
    return ET.tostring(root[0],encoding='unicode'), sequence


def math_input(latex):
    """Return unwrapped source for validation and the exact clipboard expression."""
    raw = latex.strip()
    for left, right in (('$$','$$'), ('$', '$'), (r'\(', r'\)'), (r'\[', r'\]')):
        if raw.startswith(left) or raw.endswith(right):
            if not (raw.startswith(left) and raw.endswith(right)):
                raise ValueError('Unbalanced math delimiters')
            inner = raw[len(left):-len(right)].strip()
            if not inner or re.search(r'(?<!\\)\$', inner):
                raise ValueError('Expected one nonempty math expression')
            return inner, raw
    if re.search(r'(?<!\\)\$', raw):
        raise ValueError('Unexpected dollar delimiter')
    # Bare algebra is otherwise frequently pasted as a single MathType text run.
    if '\\' not in raw:
        return raw, '$' + raw + '$'
    return raw, raw


def check_conversion(latex, xml):
    tree = ET.fromstring(xml)
    if not any(e.tag in ('mi', 'mn', 'mo') and (e.text or '').strip()
               for e in tree.iter()):
        raise ValueError('MathType produced text only, no mathematical tokens')
    if tree.find('.//merror') is not None or tree.tag == 'merror':
        raise ValueError('Invalid MathML')
    text = ''.join(tree.itertext()).replace('−','-')
    if '\\' in text or '\ufffd' in text or '\u25a1' in text:
        raise ValueError('MathType returned unconverted text or placeholders')
    for token, tag in (('^','msup'),('_','msub'),(r'\frac','mfrac'),(r'\sqrt','msqrt')):
        if token in latex and tree.find('.//'+tag) is None and tree.tag != tag:
            alternatives = {'^':['msubsup','mover','munderover'],'_':['msubsup','munder','munderover'],
                            r'\sqrt':['mroot']}.get(token,[])
            if not any(e.tag in alternatives for e in tree.iter()):
                raise ValueError('Expected mathematical structure: '+tag)
    if r'\\' in latex and len(list(tree.iter('mtr'))) < 2:
        raise ValueError('Expected multiline expression')
    # Independent token check for simple algebra, including one-column arrays.
    plain = re.sub(r'\\begin\{array\}\{[lcr]+\}|\\end\{array\}', '', latex)
    rows = re.sub(r'[\s{}^_$&]', '', plain).split(r'\\')
    if all(re.fullmatch(r'[A-Za-z0-9=+().,/-]+',s) for s in rows):
        for node in tree.iter():
            if node.tag in ('mtext', 'ms') and (node.text or '').strip():
                raise ValueError('Text inside simple algebra')
            if node.tag in ('mi', 'mn') and re.search(r'[=+\-−]', node.text or ''):
                raise ValueError('Operator embedded in a literal')
        operators = ''.join(e.text or '' for e in tree.iter('mo')).replace('−','-')
        if re.findall(r'[=+\-]', operators) != re.findall(r'[=+\-]', plain):
            raise ValueError('Simple algebra operators not parsed as math')
        if re.search(r'[a-zA-Z]', plain) and not any(True for _ in tree.iter('mi')):
            raise ValueError('Simple algebra has no identifiers')
        actual = [''.join(e.itertext()).replace('−','-') for e in tree.iter('mtr')] or [text]
        if rows != actual:
            raise ValueError('MathType tokens or line boundaries differ from source')


def focus_word(event, state):
    hwnd = event['window']
    def owned():
        if ui._window_class(hwnd) != 'OpusApp':
            return False
        pid, app = window_process(hwnd)
        return pid == event['pid'] and app.name.lower() == 'winword.exe'
    state['focus'].append('word:' + desktop_focus.activate(hwnd, owned))


def double_click(event):
    hwnd = event['window']
    if event['width'] < 2 or event['height'] < 2 or ui._window_class(hwnd) != 'OpusApp':
        raise RuntimeError('No visible Word target')
    point = w.POINT(event['x']+event['width']//2, event['y']+event['height']//2)
    saved, now = w.POINT(), w.POINT()
    if not U.GetCursorPos(c.byref(saved)):
        raise RuntimeError('Cannot locate pointer')
    try:
        if not desktop_focus.under_pointer(point, hwnd) or U.GetForegroundWindow() != hwnd:
            raise RuntimeError('Word target obscured')
        if not U.SetCursorPos(point.x, point.y):
            raise RuntimeError('Cannot position pointer')
        time.sleep(.10)
        for _ in range(2):
            if (not U.GetCursorPos(c.byref(now)) or (now.x, now.y) != (point.x, point.y)
                    or not desktop_focus.under_pointer(point, hwnd)
                    or not desktop_focus.idle_buttons() or U.GetForegroundWindow() != hwnd):
                raise RuntimeError('Pointer moved or Word lost focus')
            U.mouse_event(2, 0, 0, 0, 0)
            U.mouse_event(4, 0, 0, 0, 0)
            time.sleep(.07)
        time.sleep(.12)
    finally:
        if U.GetCursorPos(c.byref(now)) and (now.x, now.y) == (point.x, point.y):
            U.SetCursorPos(saved.x, saved.y)


def interact(path, marker, latex, state):
    source, clipboard_latex = math_input(latex)
    state.update(math_mode_added=clipboard_latex != latex.strip(), focus=[], click_attempts=0)
    check_word_prompt()
    events = queue.Queue()
    bridge = Path(__file__).with_name('marker_word.ps1')
    proc = subprocess.Popen(['powershell.exe','-NoProfile','-NonInteractive','-File',str(bridge)],
                            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                            creationflags=subprocess.CREATE_NO_WINDOW)
    def pump():
        for line in proc.stdout:
            events.put(line)
        events.put(None)
    def send(**data):
        proc.stdin.write(json.dumps(data).encode()+b'\n')
        proc.stdin.flush()
    threading.Thread(target=pump,daemon=True).start()
    scratch = edit = previous = sequence = None
    deadline = time.monotonic()+230
    try:
        send(path=str(path), marker=marker, focus_protocol=1)
        while True:
            stage = state['failed_stage']
            seconds = min(deadline-time.monotonic(), 50 if stage=='word_start' else 35)
            try:
                line = events.get(timeout=max(0,seconds))
            except queue.Empty:
                raise TimeoutError(f'{stage} timed out; check Word dialogs')
            if not line:
                raise RuntimeError(f'Word bridge closed unexpectedly: {proc.poll()}')
            try:
                event = json.loads(line)
            except ValueError:
                raise RuntimeError(line.decode('utf-8','replace')[:400])
            state['failed_stage'] = stage = event['stage']
            if 'error' in event:
                detail = event['error']
                if '80010001' in detail or '8001010A' in detail:
                    detail += ' (Word busy: check licensing, activation and modal dialogs)'
                raise RuntimeError(f"Word line {event['line']}: {detail}")
            if stage == 'convert':
                state['failed_stage'] = 'mathtype_launch'
                before = editors()
                subprocess.Popen([str(ui.MATHTYPE_EXE)],stdin=subprocess.DEVNULL,
                                 stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
                scratch = wait_for(lambda:new_editor(before),15,'No new MathType window')
                time.sleep(.5)
                state['failed_stage'] = 'mathtype_input'
                focus_editor(scratch, state)
                previous = ui.get_clipboard_text()
                ui.set_clipboard_text(clipboard_latex)
                sequence = U.GetClipboardSequenceNumber()
                key(scratch,ui.VK_V)
                time.sleep(2.5)
                state['failed_stage'] = 'mathtype_copy'
                xml, sequence = read_mathml(scratch)
                state['failed_stage'] = 'mathml_validate'
                check_conversion(source, xml)
                state['failed_stage'] = 'word_paste'
                send(sequence=sequence)
            elif stage == 'word_focus':
                close_editor(scratch, True)
                scratch = None
                before = editors()
                focus_word(event, state)
                # Word resolves a fresh point only after the scratch editor has closed.
                send(ready=True)
            elif stage == 'double_click':
                if editors() != before or event['attempt'] != state['click_attempts'] + 1:
                    raise RuntimeError('Unexpected editor or double-click sequence')
                state['click_attempts'] += 1
                old_dpi = U.SetThreadDpiAwarenessContext(c.c_void_p(-4))
                try:
                    double_click(event)
                finally:
                    if old_dpi:
                        U.SetThreadDpiAwarenessContext(c.c_void_p(old_dpi))
                try:
                    edit = wait_for(lambda:new_editor(before), 12,
                                    'Double-click did not open MathType')
                except TimeoutError:
                    hwnd = event['window']
                    if (state['click_attempts'] != 1 or U.GetForegroundWindow() != hwnd
                            or not U.IsWindowEnabled(hwnd) or editors() != before):
                        raise
                    send(retry=True)
                    continue
                state['failed_stage'] = 'mathtype_readback'
                time.sleep(.65)
                focus_editor(edit, state)
                actual, sequence = read_mathml(edit)
                check_conversion(source, actual)
                if actual != xml:
                    raise ValueError('MathML differs after reopening and double-clicking')
                close_editor(edit)
                edit = None
                send(verified=True)
            elif stage == 'done':
                if proc.wait(10)!=0:
                    raise RuntimeError('Word bridge exited with failure')
                return dict(start=event['start'],inline_before=event['before'],inline_after=event['after'],
                            host=event['host'],prog_id='Equation.DSMT4',reopened=True,
                            double_click=True,mathml_verified=True,mathml=actual,context_verified=True)
    finally:
        with contextlib.suppress(OSError):
            proc.stdin.close()
        for hwnd in (edit,scratch):
            if hwnd:
                with contextlib.suppress(Exception):
                    close_editor(hwnd, hwnd==scratch)
        if previous is not None and sequence==U.GetClipboardSequenceNumber():
            with contextlib.suppress(Exception):
                ui.set_clipboard_text(previous)
        try:
            proc.wait(10)
        except subprocess.TimeoutExpired:
            # Only our powershell helper. Word/MathType/WPS must never be killed.
            proc.terminate()
            proc.wait(5)
        proc.stdout.close()


def insert(input_docx, output_docx, marker, latex):
    state = dict(success=False,version=__version__,failed_stage='validate',entry=str(Path(__file__).with_name('server_jsonl.py')))
    try:
        if not isinstance(latex,str) or not latex.strip() or '\0' in latex:
            raise ValueError('Non-empty LaTeX required')
        math_input(latex)
        src, out = paths(input_docx,output_docx)
        state['failed_stage'] = 'source_lock'
        with read_lock(src):
            data = src.read_bytes()
            state['input_sha256'] = hashlib.sha256(data).hexdigest()
            state['failed_stage'] = 'marker_count'
            original = check_marker(src,marker)
            state['failed_stage'] = 'staging'
            with tempfile.TemporaryDirectory(prefix='.mt-',dir=out.parent,ignore_cleanup_errors=True) as tmp:
                staged = Path(tmp)/'check.docx'
                staged.write_bytes(data)
                state['failed_stage'] = 'word_start'
                result = interact(staged,marker,latex,state)
                state['failed_stage'] = 'publish'
                if src.read_bytes()!=data:
                    raise ValueError('Source changed')
                result['embedding'] = check_saved_package(staged,original,marker)
                # Windows rename fails atomically if another writer created out.
                os.rename(staged,out)
        state.update(result,success=True,failed_stage=None,output_docx=str(out))
    except Exception as exc:
        state['error'] = str(exc)
    return state
