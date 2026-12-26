"""核对本机模型的调用边界。整个测试只操作内存中的模拟请求。"""
import sys
import unittest
from pathlib import Path
from unittest.mock import patch
import urllib.request

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
import vision_ocr as ocr
import delivery_ocr as slips


class LocalVisionTests(unittest.TestCase):
    def test_only_local_model(self):
        with patch('urllib.request.OpenerDirector.open') as send:
            for url in ('https://example.invalid/api/generate',
                        'http://127.0.0.1:11434.other.invalid/api/generate',
                        'http://127.0.0.1:11434@other.invalid/api/generate'):
                with self.assertRaises(ValueError):
                    ocr.open_local(url, 1)
            send.assert_not_called()
            request = urllib.request.Request(ocr.OLLAMA + '/api/generate', data=b'{}')
            slips.open_local(request, 3)
            send.assert_called_once_with(request, timeout=3)

    def test_no_proxy_or_redirect(self):
        with patch('urllib.request.build_opener') as build:
            ocr.open_local(ocr.OLLAMA + '/api/version', 1)
            proxy, redirect = build.call_args.args
            self.assertEqual(proxy.proxies, {})
            self.assertIsNone(redirect.redirect_request(None, None, 302, '', {}, 'https://example.invalid'))

    def test_existing_service_is_not_restarted(self):
        with patch.object(ocr, 'open_local'), patch.object(ocr.subprocess, 'Popen') as launch:
            ocr.ensure_ollama()
            launch.assert_not_called()


if __name__ == '__main__':
    unittest.main()
