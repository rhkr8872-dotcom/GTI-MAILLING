import ssl
import unittest
from unittest.mock import Mock
from gti_drive_upload import ReconnectingService

class TransportTests(unittest.TestCase):
    def test_read_reconnects(self):
        first, second = Mock(), Mock()
        first.files.return_value.list.return_value.execute.side_effect = ssl.SSLEOFError('closed')
        second.files.return_value.list.return_value.execute.return_value = {'files': []}
        factory = Mock(side_effect=[first, second])
        client = ReconnectingService(factory, sleep=lambda _: None)
        self.assertEqual(client.files().list(q='x').execute(), {'files': []})
        first.close.assert_called_once()
        self.assertEqual(factory.call_count, 2)

    def test_ambiguous_create_is_not_replayed(self):
        service = Mock()
        service.files.return_value.create.return_value.execute.side_effect = ssl.SSLEOFError('closed')
        factory = Mock(return_value=service)
        with self.assertRaises(ssl.SSLEOFError):
            ReconnectingService(factory, sleep=lambda _: None).files().create(body={}).execute()
        self.assertEqual(factory.call_count, 1)

    def test_retries_are_bounded(self):
        service = Mock()
        service.files.return_value.get.return_value.execute.side_effect = ssl.SSLEOFError('closed')
        client = ReconnectingService(lambda: service, sleep=lambda _: None)
        with self.assertRaises(ssl.SSLEOFError):
            client.files().get(fileId='x').execute()
        self.assertEqual(service.files.return_value.get.return_value.execute.call_count, 3)
