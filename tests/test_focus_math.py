"""Regression tests for guarded window focus and MathType text-mode paste."""
import unittest
from unittest.mock import patch, Mock
from mcp_mathtype import desktop_focus as focus, marker_insert as mt


class ConversionTests(unittest.TestCase):
    def test_bare_and_delimited(self):
        s = 'T=aU+b'
        self.assertEqual(mt.math_input(' '+s+' '), (s, '$'+s+'$'))
        for wrapped in ('$T=aU+b$', '$$T=aU+b$$', r'\(T=aU+b\)', r'\[T=aU+b\]'):
            self.assertEqual(mt.math_input(wrapped), (s, wrapped))
        array = r'\begin{array}{l}a+b=10\\4a+b=70\end{array}'
        self.assertEqual(mt.math_input(array), (array, array))

    def test_bad_delimiters(self):
        for s in ('$x', 'x$', '$x$ $y$', '$$', r'\(x\]'):
            with self.subTest(s=s), self.assertRaises(ValueError):
                mt.math_input(s)

    def test_false_success_as_text(self):
        for xml in ('<mtext>T=aU+b</mtext>', '<mi>T=aU+b</mi>',
                    '<mi>T</mi><mtext>=aU+b</mtext>',
                    '<mi>T</mi><mo>=</mo><mi>aU+b</mi>'):
            with self.subTest(xml=xml), self.assertRaises(ValueError):
                mt.check_conversion('T=aU+b', '<mrow>'+xml+'</mrow>')

    def test_simple_equation_and_units(self):
        mt.check_conversion('T=aU+b', '<mrow><mi>T</mi><mo>=</mo><mi>a</mi>'
                            '<mi>U</mi><mo>+</mo><mi>b</mi></mrow>')
        mt.check_conversion(r'1\text{ V}', '<mrow><mn>1</mn><mtext>V</mtext></mrow>')

    def test_array_rows_checked(self):
        xml = ('<mtable><mtr><mtd><mi>a</mi><mo>=</mo><mn>1</mn></mtd></mtr>'
               '<mtr><mtd><mi>b</mi><mo>=</mo><mn>2</mn></mtd></mtr></mtable>')
        src = r'\begin{array}{l}a=1\\b=2\end{array}'
        mt.check_conversion(src, xml)
        with self.assertRaises(ValueError):
            mt.check_conversion(src, xml.replace('<mn>2', '<mn>3'))


class FocusTests(unittest.TestCase):
    def setUp(self):
        self.u = Mock()
        self.u.IsIconic.return_value = False
        self.u.GetAsyncKeyState.return_value = 0
        self.u.GetForegroundWindow.return_value = 99
        for p in (patch.object(focus, 'U', self.u), patch.object(focus.time, 'sleep')):
            p.start()
            self.addCleanup(p.stop)

    def test_caption_recovery(self):
        def restore(*args):
            self.u.GetForegroundWindow.return_value = 12
        with patch.object(focus, '_caption_focus', side_effect=restore) as click:
            self.assertEqual(focus.activate(12, lambda: True), 'caption')
            click.assert_called_once()

    def test_focus_denied_is_bounded(self):
        with patch.object(focus, '_caption_focus') as click, self.assertRaises(RuntimeError):
            focus.activate(12, lambda: True)
        click.assert_called_once()
        self.u.SetForegroundWindow.assert_called_once()

    def test_blocked_window(self):
        self.u.IsWindowEnabled.return_value = False
        with self.assertRaises(RuntimeError):
            focus.activate(12, lambda: True)
        self.u.SetForegroundWindow.assert_not_called()

    def test_no_keys_after_focus_loss(self):
        with patch.object(mt, 'U', self.u), patch.object(mt, 'editors', return_value={12}), \
                patch.object(mt.ui, '_hotkey') as key, self.assertRaises(RuntimeError):
            mt.key(12, mt.ui.VK_V)
        key.assert_not_called()

    def test_no_click_when_covered(self):
        self.u.GetAncestor.return_value = 44
        with patch.object(mt, 'U', self.u), patch.object(mt.ui, '_window_class', return_value='OpusApp'), \
                self.assertRaises(RuntimeError):
            mt.double_click(dict(window=12, x=20, y=10, width=40, height=24))
        self.u.mouse_event.assert_not_called()

    def test_identity_changed_before_key(self):
        self.u.GetForegroundWindow.return_value = 12
        with self.assertRaises(RuntimeError):
            focus.activate(12, Mock(side_effect=[True, False]))
        self.u.mouse_event.assert_not_called()

    def test_caption_refuses_unverified_hit_and_restores_topmost(self):
        self.u.GetDpiForWindow.return_value = 144
        self.u.SetThreadDpiAwarenessContext.return_value = 1
        self.u.GetWindowLongW.return_value = 0
        with patch.object(focus, '_caption', return_value=False):
            focus._caption_focus(12, lambda: None)
        self.assertEqual([s.args[1] for s in self.u.SetWindowPos.call_args_list], [-1, -2])
        self.u.mouse_event.assert_not_called()
