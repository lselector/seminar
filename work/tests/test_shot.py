#!/usr/bin/env python3
"""
Tests for sources/element_shot.py, the Chrome driver.

What these protect: a page that keeps Chrome busy must not
hang a step. Each page session gives up at its deadline
with a RuntimeError, which the callers turn into "the old
picture or numbers stay".

Usage:
    python3 -m tests.test_shot

Created: 2026-12-11
Last updated: 2026-12-11
"""

import json
import time

import websocket

from sources import element_shot as E
from tests.runner import run


class BusySocket:
    """A socket that streams events but never answers."""

    # --------------------------------------
    def __init__(self):
        """Start with no timeout set."""
        self.timeout = None

    # --------------------------------------
    def send(self, _):
        """Accept a command and do nothing with it."""

    # --------------------------------------
    def settimeout(self, seconds):
        """Remember the timeout the client asked for."""
        self.timeout = seconds

    # --------------------------------------
    def recv(self):
        """An event, never a reply; time out when due."""
        time.sleep(0.01)
        if self.timeout is not None and self.timeout < 0.02:
            raise websocket.WebSocketTimeoutException("late")
        return json.dumps({"method": "Page.frameNavigated"})


# --------------------------------------------------------------
def test_a_busy_page_cannot_hang_a_call():
    """Events with no reply end in RuntimeError at the limit."""
    cdp = E.Cdp(BusySocket(), limit=0.3)
    start = time.time()
    try:
        cdp.call("Page.captureScreenshot")
        assert False, "call should have given up"
    except RuntimeError as exc:
        assert "no answer" in str(exc)
    assert time.time() - start < 1.0


# --------------------------------------------------------------
def test_the_session_limit_is_20_seconds():
    """The limit the author asked for."""
    assert E.SESSION_LIMIT == 20


# --------------------------------------------------------------
if __name__ == "__main__":
    run(globals())
