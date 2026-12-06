import unittest
from unittest.mock import Mock, patch

from substack_stacker.client import fetch_post_list


class ArchivePaginationTests(unittest.TestCase):
    @patch("substack_stacker.client.time.sleep")
    @patch("substack_stacker.client._request_with_retry")
    def test_follows_cursor_until_exhausted(self, request, sleep):
        request.side_effect = [
            Mock(status_code=200, json=lambda: {"posts": [{"id": 1}], "nextCursor": "next"}),
            Mock(status_code=200, json=lambda: {"posts": [{"id": 2}], "nextCursor": None}),
        ]
        self.assertEqual(fetch_post_list("example", delay=0), [{"id": 1}, {"id": 2}])
        self.assertEqual(request.call_args_list[0].kwargs["params"], {"sort": "new", "limit": 12})
        self.assertEqual(request.call_args_list[1].kwargs["params"], {"sort": "new", "cursor": "next", "limit": 12})

    @patch("substack_stacker.client._request_with_retry")
    def test_limit_stops_pagination(self, request):
        request.return_value = Mock(status_code=200, json=lambda: {
            "posts": [{"id": 1}, {"id": 2}], "nextCursor": "next"
        })
        self.assertEqual(fetch_post_list("example", limit=1), [{"id": 1}])
        self.assertEqual(request.call_count, 1)


if __name__ == "__main__":
    unittest.main()
