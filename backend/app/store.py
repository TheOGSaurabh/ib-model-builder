"""In-memory session store. No database, no lingering files."""
from __future__ import annotations

import threading
import uuid
from collections import OrderedDict

MAX_ITEMS = 32


class MemoryStore:
    def __init__(self) -> None:
        self._items: OrderedDict[str, dict] = OrderedDict()
        self._lock = threading.Lock()

    def put(self, item: dict) -> str:
        key = uuid.uuid4().hex
        with self._lock:
            self._items[key] = item
            while len(self._items) > MAX_ITEMS:
                self._items.popitem(last=False)
        return key

    def get(self, key: str) -> dict | None:
        with self._lock:
            item = self._items.get(key)
            if item is not None:
                self._items.move_to_end(key)
            return item

    def update(self, key: str, **fields) -> dict | None:
        with self._lock:
            item = self._items.get(key)
            if item is not None:
                item.update(fields)
            return item


FILES = MemoryStore()
MODELS = MemoryStore()
