"""Unit checks for the disposable Word host's COM ownership."""

import pytest

from conftest import WordHost


def test_documents_are_released_before_quit():
    events = []

    class Document:
        def Close(self, **kwargs):
            events.append("close")

        def __del__(self):
            events.append("release")

    class App:
        @property
        def Documents(self):
            return [Document(), Document()]

        def Quit(self, **kwargs):
            events.append("quit")

    WordHost._close_all(App())
    assert events == ["close", "release", "close", "release", "quit"]


def test_shutdown_reports_failure_and_stops_worker():
    class Worker:
        stopped = False

        def call(self, fn, timeout):
            raise RuntimeError("teardown failed")

        def shutdown(self):
            self.stopped = True

    host = WordHost.__new__(WordHost)
    host._worker = Worker()
    with pytest.raises(RuntimeError, match="teardown failed"):
        host.shutdown()
    assert host._worker.stopped


def test_quit_is_attempted_if_document_close_fails():
    events = []

    class Document:
        def Close(self, **kwargs):
            raise RuntimeError("close failed")

    class App:
        Documents = [Document()]

        def Quit(self, **kwargs):
            events.append("quit")

    with pytest.raises(RuntimeError, match="close failed"):
        WordHost._close_all(App())
    assert events == ["quit"]


def test_start_keeps_proxy_on_worker(monkeypatch):
    class App:
        pass

    app = App()
    monkeypatch.setattr("win32com.client.DispatchEx", lambda _: app)
    host = WordHost.__new__(WordHost)
    assert host._start() is None
    assert host._app is app
