"""In-place reminder review, closed-tab fallback and request dispatch."""
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from dashboard_review import DashboardReview
import web_app


class DashboardReviewTests(unittest.TestCase):
    def test_dashboard_build_tracks_code_not_settings_or_workbooks(self):
        with TemporaryDirectory() as folder:
            program = Path(folder)
            script = program / 'server.py'
            script.write_text('old')
            old = web_app.dashboard_build(program)
            (program / 'plant.xlsx').write_bytes(b'changed')
            self.assertEqual(old, web_app.dashboard_build(program))
            script.write_text('new')
            self.assertNotEqual(old, web_app.dashboard_build(program))

    def test_update_replaces_only_an_older_dashboard_from_the_same_installation(self):
        presence = dict(application='ecoreco-certificates', installation=web_app.installation_id(web_app.ROOT))
        connection = Mock()
        reply = connection.getresponse.return_value
        reply.status = 200
        reply.read.return_value = b'{"ok":true}'
        with patch.object(web_app, 'HTTPConnection', return_value=connection):
            for info in [None, {}, dict(presence, build=web_app.DASHBOARD_BUILD),
                         dict(presence, build='old', installation='different')]:
                self.assertFalse(web_app.retire_previous_dashboard(8765, info))
            connection.request.assert_not_called()
            self.assertTrue(web_app.retire_previous_dashboard(8765, dict(presence, build='old')))
            connection.request.assert_called_once_with('POST', '/api/stop', '{}', {'Content-Type':'application/json'})

    def test_legacy_server_is_verified_before_graceful_upgrade(self):
        presence = dict(application='ecoreco-certificates')
        connection = Mock()
        reply = connection.getresponse.return_value
        reply.status = 200
        reply.read.side_effect = [b'{}', b'{"certificate_folder":"other"}',
                                  json.dumps({'certificate_folder':str(web_app.ROOT / 'Certificates')}).encode(),
                                  b'{"ok":true}']
        with patch.object(web_app, 'HTTPConnection', return_value=connection):
            self.assertFalse(web_app.retire_previous_dashboard(8765, presence))
            self.assertFalse(web_app.retire_previous_dashboard(8765, presence))
            self.assertTrue(web_app.retire_previous_dashboard(8765, presence))
        self.assertEqual([call.args[0] for call in connection.request.call_args_list], ['GET','GET','GET','POST'])

    def test_upgrade_binds_same_port_after_old_listener_closes(self):
        replacement = Mock()
        with patch.object(web_app, 'ThreadingHTTPServer', side_effect=[OSError(), replacement]) as launch, \
                patch.object(web_app.time, 'sleep'):
            self.assertIs(web_app.bind_replacement(8767), replacement)
            self.assertEqual([call.args[0] for call in launch.call_args_list], [('127.0.0.1', 8767)] * 2)

    def test_running_dashboard_hands_its_port_to_an_updated_build(self):
        import threading
        from http.server import ThreadingHTTPServer
        from http.client import HTTPConnection
        from contextlib import closing
        with TemporaryDirectory() as folder, patch.object(web_app, 'ROOT', Path(folder)), \
                patch.object(web_app, 'STOPPING', False), patch.object(web_app, 'SERVER', None):
            old = ThreadingHTTPServer(('127.0.0.1', 0), web_app.Handler)
            port = old.server_port
            web_app.SERVER = old
            def run():
                with old:
                    old.serve_forever(poll_interval=.02)
            thread = threading.Thread(target=run, daemon=True)
            thread.start()
            try:
                with closing(HTTPConnection('127.0.0.1', port, timeout=5)) as client:
                    client.request('GET', '/api/dashboard-review')
                    info = json.loads(client.getresponse().read())
                self.assertFalse(web_app.retire_previous_dashboard(port, info))
                with patch.object(web_app, 'DASHBOARD_BUILD', 'updated'):
                    self.assertTrue(web_app.retire_previous_dashboard(port, info))
                with web_app.bind_replacement(port) as replacement:
                    self.assertEqual(replacement.server_port, port)
            finally:
                old.shutdown()
                thread.join(3)
            self.assertFalse(thread.is_alive())

    def test_review_goes_to_one_visible_tab_and_is_acknowledged(self):
        coordinator = DashboardReview()
        coordinator.presence('visible', True)
        coordinator.presence('hidden', False)
        request = coordinator.request()
        self.assertTrue(request['reused'])
        self.assertIsNone(coordinator.presence('hidden', False))
        self.assertEqual(coordinator.presence('visible', True)['id'], request['request_id'])
        self.assertFalse(coordinator.status(request['request_id'])['acknowledged'])
        coordinator.presence('visible', True, acknowledged=request['request_id'])
        self.assertTrue(coordinator.status(request['request_id'])['acknowledged'])
        self.assertIsNone(coordinator.presence('visible', True))

    def test_closed_tabs_expire_and_cancel_prevents_a_delayed_tab_from_handling_fallback(self):
        coordinator = DashboardReview()
        with patch('dashboard_review.time.monotonic', return_value=0):
            coordinator.presence('tab', True)
            request = coordinator.request()
        coordinator.status(request['request_id'], cancel=True)
        self.assertIsNone(coordinator.presence('tab', True))
        with patch('dashboard_review.time.monotonic', return_value=10**12):
            self.assertFalse(coordinator.request()['reused'])

    def test_cancel_racing_with_receipt_does_not_open_a_duplicate_page(self):
        coordinator = DashboardReview()
        coordinator.presence('tab')
        request = coordinator.request()
        coordinator.presence('tab', acknowledged=request['request_id'])
        self.assertTrue(coordinator.status(request['request_id'], cancel=True)['acknowledged'])

    def test_review_and_presence_do_not_wait_for_certificate_publication(self):
        coordinator = DashboardReview()
        coordinator.presence('tab')
        handler = object.__new__(web_app.Handler)
        handler.path = '/api/dashboard-review'
        handler.headers = {'Host':'127.0.0.1','Content-Length':'2'}
        handler.rfile = BytesIO(b'{}')
        handler.send_json = Mock()
        with patch.object(web_app, 'DASHBOARD_REVIEW', coordinator), \
                patch.object(web_app, 'STOPPING', False), patch.object(web_app, 'OPERATION_LOCK') as lock:
            handler.do_POST()
        lock.__enter__.assert_not_called()
        self.assertTrue(handler.send_json.call_args.args[0]['reused'])
        self.assertFalse(handler.send_json.call_args.args[0]['changed'])

    def test_startup_does_not_open_a_new_page_when_existing_tab_receives_review(self):
        connection = Mock()
        response = Mock(status=200)
        response.getheader.return_value = 'application/json'
        response.read.return_value = b'{"application":"ecoreco-certificates","changed":false}'
        connection.getresponse.return_value = response
        with patch.object(web_app, 'HTTPConnection', return_value=connection), \
                patch.object(web_app, 'ensure_certificate_folders'), \
                patch.object(web_app, 'reuse_dashboard', return_value=True) as reuse, \
                patch.object(web_app.webbrowser, 'open') as open_browser:
            web_app.main(attention=True)
        reuse.assert_called_once_with(8765)
        open_browser.assert_not_called()

    def test_reuse_waits_for_receipt_and_focus_does_not_launch_a_browser(self):
        connection = Mock()
        request = Mock(status=200); request.read.return_value = json.dumps({'reused':True,'request_id':'review'}).encode()
        receipt = Mock(status=200); receipt.read.return_value = b'{"acknowledged":true}'
        connection.getresponse.side_effect = [request,receipt]
        with patch.object(web_app, 'HTTPConnection', return_value=connection), \
                patch.object(web_app, 'focus_dashboard_window') as focus:
            self.assertTrue(web_app.reuse_dashboard(8765))
        focus.assert_called_once()
        self.assertEqual(json.loads(connection.request.call_args.args[2]), {'request_id':'review'})


if __name__ == '__main__':
    unittest.main()
