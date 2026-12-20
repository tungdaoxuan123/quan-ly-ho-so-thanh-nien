"""In-memory attempt limiter: blocks a key after too many hits inside a time window."""

import threading
import time
from collections import defaultdict, deque


class Throttle:
    def __init__(self, limit, window_seconds):
        self.limit = limit
        self.window = window_seconds
        self._hits = defaultdict(deque)
        self._lock = threading.Lock()

    def _prune(self, key, now):
        hits = self._hits[key]
        while hits and now - hits[0] > self.window:
            hits.popleft()
        return hits

    def blocked(self, key):
        with self._lock:
            return len(self._prune(key, time.monotonic())) >= self.limit

    def record(self, key):
        with self._lock:
            now = time.monotonic()
            self._prune(key, now).append(now)

    def clear(self, key):
        with self._lock:
            self._hits.pop(key, None)


# Guards against guessing passwords and mass-scraping or spamming the public guest pages.
login_failures = Throttle(limit=5, window_seconds=15 * 60)
guest_lookups = Throttle(limit=30, window_seconds=10 * 60)
guest_saves = Throttle(limit=5, window_seconds=60 * 60)
TOO_MANY_ATTEMPTS = "Bạn thao tác quá nhiều lần. Vui lòng thử lại sau ít phút."
