"""Network guard for unit tests: any real socket connection fails the test."""
from __future__ import annotations

import socket
from unittest import mock

_patchers: list[mock._patch] = []


class NetworkBlockedError(RuntimeError):
    pass


def _blocked(*_args, **_kwargs):
    raise NetworkBlockedError("Unit tests must not open network connections.")


def block_network() -> None:
    if _patchers:
        return
    for target in ("socket.socket.connect", "socket.socket.connect_ex", "socket.create_connection"):
        patcher = mock.patch(target, _blocked)
        patcher.start()
        _patchers.append(patcher)


def unblock_network() -> None:
    while _patchers:
        _patchers.pop().stop()


__all__ = ["NetworkBlockedError", "block_network", "unblock_network", "socket"]
