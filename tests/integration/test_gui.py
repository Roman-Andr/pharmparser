"""A smoke test for the actual window.

Everything the app *does* is covered headless through the controller, so this only
has to answer the question nothing else can: does the toolkit still build the
window and run the callbacks? That question is worth asking automatically —
customtkinter went 5.x to 6.0 during this project's life, and nothing else in the
suite would have noticed if the widgets had changed under it.

Skipped only where there is genuinely no display. Windows and macOS give Tk one
without an X server; Linux needs `DISPLAY`, so on a headless machine run it under
one:

    xvfb-run -a uv run pytest tests/integration/test_gui.py
"""

from __future__ import annotations

import contextlib
import json
import os
import sys
import threading
import time
from pathlib import Path

import pytest

from pharmparser.scraping import ScrapeError

NEEDS_X11 = sys.platform not in ("win32", "darwin")
HAS_DISPLAY = not NEEDS_X11 or bool(os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY"))

pytestmark = pytest.mark.skipif(
    not HAS_DISPLAY, reason="no display; run under xvfb-run to exercise the GUI"
)

CONFIG = {
    "profiles": {"Основной": {"Аптека 1": "https://tabletka.by/pharmacies/111"}},
    "settings": {"fileName": "out.xlsx", "title": "Тест"},
    "request": {
        "url": "https://tabletka.by/api/drug-availability/drugs-by-pharmacy/",
        "headers": {"User-Agent": "PharmParser-test"},
    },
}


@pytest.fixture
def config_file(tmp_path: Path) -> Path:
    path = tmp_path / "config.json"
    path.write_text(json.dumps(CONFIG, ensure_ascii=False), encoding="utf-8")
    return path


@pytest.fixture
def app(config_file: Path):
    from pharmparser.ui import App

    window = App(config_file=config_file, check_for_updates=False)
    window.update_idletasks()
    try:
        yield window
    finally:
        # A test may have closed it already, which destroys the window itself.
        with contextlib.suppress(Exception):
            window.destroy()


def type_into(field, text: str) -> None:
    field.delete(0, "end")
    field.insert(0, text)


def test_the_window_builds_from_a_config(app) -> None:
    assert app.title() == "PharmParser"
    assert [profile.name for profile in app.profiles] == ["Основной"]
    assert app.current_profile is not None
    assert len(app.current_profile.entries) == 1
    assert app.title_field.get() == "Основной"
    assert app.parse_button.cget("state") == "normal"


def test_the_window_opens_dark_and_remembers_a_switch_to_light(app, config_file: Path) -> None:
    import customtkinter

    from pharmparser.config.ui_state import load_ui_state, ui_state_path

    assert customtkinter.get_appearance_mode() == "Dark"

    app.appearance.set("Светлая")
    app._appearance_changed("Светлая")

    assert customtkinter.get_appearance_mode() == "Light"
    assert load_ui_state(ui_state_path(config_file)).appearance == "light"
    customtkinter.set_appearance_mode("dark")


def test_add_and_delete_entry(app) -> None:
    app.add_entry()
    app.update_idletasks()
    assert len(app.current_profile.entries) == 2

    app.delete_entry()
    app.update_idletasks()
    assert len(app.current_profile.entries) == 1


def test_entry_delete_requires_two_clicks(app) -> None:
    app.add_entry()
    first, second = app.current_profile.entries

    first.delete_button.invoke()

    assert first.delete_button.cget("text") == "Удалить?"
    assert app.current_profile.entries == [first, second]

    first.delete_button.invoke()

    assert app.current_profile.entries == [second]


def test_an_invalid_row_is_flagged_and_blocks_parsing(app) -> None:
    entry = app.current_profile.entries[0]
    type_into(entry.url, "https://tabletka.by/pharmacies/Not_A_Slug")
    app.current_profile.validate()

    assert entry.check.status == "invalid"
    assert entry.hint.winfo_manager() == "grid"
    assert app.parse_button.cget("state") == "disabled"

    type_into(entry.url, "https://tabletka.by/pharmacies/222")
    app.current_profile.validate()

    assert entry.check.status == "ready"
    assert app.parse_button.cget("state") == "normal"


def test_duplicate_pharmacy_names_are_flagged(app) -> None:
    second = app.current_profile.add_entry()
    type_into(second.text, "Аптека 1")
    type_into(second.url, "https://tabletka.by/pharmacies/222")
    summary = app.current_profile.validate()

    assert summary.invalid == 2
    assert app.parse_button.cget("state") == "disabled"


def test_add_select_and_delete_profile(app) -> None:
    app.add_profile()
    app.update_idletasks()
    assert [profile.name for profile in app.profiles] == ["Основной", "Profile 2"]
    assert app.current_profile.name == "Profile 2"
    assert list(app.selector.buttons) == ["Основной", "Profile 2"]

    app.select_profile("Основной")
    assert app.current_profile.name == "Основной"

    app.remove_profile()
    app.update_idletasks()
    assert [profile.name for profile in app.profiles] == ["Profile 2"]
    assert app.current_profile.name == "Profile 2"


def test_the_last_profile_cannot_be_deleted(app) -> None:
    app.remove_profile()
    assert [profile.name for profile in app.profiles] == ["Основной"]
    assert app.delete_profile_button.cget("state") == "disabled"


def test_a_profile_is_renamed_from_its_title(app) -> None:
    app.rename_profile("  Гомель ")
    assert app.current_profile.name == "Гомель"
    assert "Гомель" in app.selector.buttons


def test_a_clashing_or_blank_rename_is_refused(app) -> None:
    app.add_profile()
    app.rename_profile("Основной")
    assert app.current_profile.name == "Profile 2"
    assert app.toasts.message == "Профиль «Основной» уже есть"

    app.rename_profile("   ")
    assert app.current_profile.name == "Profile 2"
    assert app.title_field.get() == "Profile 2"


def test_a_failure_clears_the_progress_bar_and_shows_a_toast(app) -> None:
    app.processing = True
    app._show_progress(determinate=False)
    app._failed("a test failure")
    app.update_idletasks()
    assert app.processing is False
    assert app.toasts.message == "a test failure"
    assert not app.progress.winfo_ismapped()


def run_loop(app, action, timeout: float = 10.0) -> None:
    """Run the real event loop, doing ``action`` inside it, until the app goes idle.

    The click has to happen while the loop is running, exactly as it does for a
    user: the worker hands its result back with ``self.after``, and Tk only accepts
    a call from another thread while the main thread sits in ``mainloop``. Polling
    with ``update()`` instead would raise "main thread is not in main loop" — which
    is the whole reason B5's rule is "marshal back", not "call from the worker".
    """
    deadline = time.monotonic() + timeout
    timed_out: list[bool] = []

    def check() -> None:
        if not app.processing:
            app.quit()
        elif time.monotonic() > deadline:
            timed_out.append(True)
            app.quit()
        else:
            app.after(10, check)

    def start() -> None:
        action()
        app.after(10, check)

    app.after(0, start)
    app.mainloop()
    if timed_out:
        raise AssertionError("the worker never reported back")


def test_parse_runs_off_the_main_thread_and_reports_back(
    app, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """B5: Tkinter is not thread-safe, so the worker must touch no widget.

    Checked by watching where the work happens and where the result is delivered:
    the scrape on a worker thread, the file opened on Tk's own.
    """
    workbook = tmp_path / "report.xlsx"
    workbook.write_bytes(b"")
    worked_on: list[str] = []
    opened: list[tuple[Path, str]] = []

    def record_thread(profile, use_cache=False, path=None, on_progress=None) -> Path:
        worked_on.append(threading.current_thread().name)
        return workbook

    monkeypatch.setattr(app.controller, "run", record_thread)
    monkeypatch.setattr(
        "pharmparser.ui.app.open_file",
        lambda path: opened.append((path, threading.current_thread().name)),
    )

    run_loop(app, app.click)

    main = threading.main_thread().name
    assert worked_on and worked_on[0] != main, "the scrape ran off the main thread"
    assert opened == [(workbook, main)], "the result was delivered on the main thread"


def test_parse_passes_the_edited_entries_and_the_cache_choice(
    app, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    calls: list[tuple] = []
    monkeypatch.setattr("pharmparser.ui.app.open_file", lambda path: None)
    def record_call(profile, use_cache=False, path=None, on_progress=None) -> Path:
        calls.append((profile, use_cache))
        return tmp_path

    monkeypatch.setattr(app.controller, "run", record_call)

    def click_with_cache() -> None:
        app.cache_switch.select()
        app.click()

    run_loop(app, click_with_cache)

    profile, use_cache = calls[0]
    assert use_cache is True
    assert [entry.name for entry in profile.pharmacies] == ["Аптека 1"]


def test_a_second_parse_is_ignored_while_one_is_running(app, monkeypatch: pytest.MonkeyPatch) -> None:
    release = threading.Event()
    calls: list[int] = []

    def blocking_run(profile, use_cache=False, path=None, on_progress=None):
        calls.append(1)
        release.wait(timeout=10)
        raise ScrapeError("done blocking")

    monkeypatch.setattr(app.controller, "run", blocking_run)

    def click_twice() -> None:
        app.click()
        app.click()  # ignored: the guard is set synchronously by the first
        app.after(50, release.set)

    run_loop(app, click_twice)

    assert calls == [1]


def test_a_scrape_failure_reaches_the_dialog(app, monkeypatch: pytest.MonkeyPatch) -> None:
    """B6 through the UI: the error text is the user's only signal."""
    def fail(profile, use_cache=False, path=None, on_progress=None) -> Path:
        raise ScrapeError("tabletka.by said no")

    monkeypatch.setattr(app.controller, "run", fail)

    run_loop(app, app.click)

    assert app.toasts.message == "tabletka.by said no"


def test_an_unexpected_failure_is_named_rather_than_hidden(app, monkeypatch: pytest.MonkeyPatch) -> None:
    def explode(profile, use_cache=False, path=None, on_progress=None) -> Path:
        raise ZeroDivisionError("division by zero")

    monkeypatch.setattr(app.controller, "run", explode)

    run_loop(app, app.click)

    assert app.toasts.message == "ZeroDivisionError: division by zero"


def test_the_progress_bar_is_cleared_afterwards(app, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("pharmparser.ui.app.open_file", lambda path: None)
    monkeypatch.setattr(app.controller, "run", lambda profile, use_cache=False, path=None, on_progress=None: tmp_path)

    run_loop(app, app.click)

    assert app.processing is False
    assert not app.progress.winfo_ismapped()
    assert app.open_button.winfo_manager() == "grid"
    assert app.current_profile.entries[0].text.cget("state") == "normal"


def test_progress_marks_each_card_as_it_finishes(app, monkeypatch: pytest.MonkeyPatch) -> None:
    second = app.current_profile.add_entry()
    type_into(second.text, "Аптека 2")
    type_into(second.url, "https://tabletka.by/pharmacies/222")
    app.current_profile.validate()
    first = app.current_profile.entries[0]
    seen: list[tuple] = []

    def run(profile, use_cache=False, path=None, on_progress=None) -> Path:
        on_progress(profile.pharmacies[0], None)
        on_progress(profile.pharmacies[1], ScrapeError("HTTP 503"))
        raise ScrapeError("Some pharmacies could not be parsed")

    monkeypatch.setattr(app.controller, "run", run)
    original = app._progressed

    def spy(name, error):
        original(name, error)
        seen.append((name, app._run_done, app.progress.get()))

    monkeypatch.setattr(app, "_progressed", spy)

    run_loop(app, app.click)

    assert [(name, done) for name, done, _ in seen] == [("Аптека 1", 1), ("Аптека 2", 2)]
    assert seen[-1][2] == pytest.approx(1.0)
    assert first.run_state == "done"
    assert second.run_state == "failed"
    assert second.hint.cget("text") == "HTTP 503"

    type_into(second.url, "https://tabletka.by/pharmacies/333")
    second._edited()
    assert second.run_state is None


def test_closing_saves_the_edited_profiles(app, config_file: Path) -> None:
    """A6: names the user chose must survive the round trip."""
    app.rename_profile("Переименованный")
    app.on_closing()

    saved = json.loads(config_file.read_text(encoding="utf-8"))
    assert list(saved["profiles"]) == ["Переименованный"]
    assert saved["settings"]["title"] == "Тест"
    assert saved["request"]["headers"] == {"User-Agent": "PharmParser-test"}


# -- updates -----------------------------------------------------------------


def test_no_update_check_when_running_from_source(app, monkeypatch: pytest.MonkeyPatch) -> None:
    """Replacing python.exe is not what anyone wants from a source checkout."""
    looked: list[bool] = []
    monkeypatch.setattr("pharmparser.update.running_frozen", lambda: False)
    monkeypatch.setattr("pharmparser.update.available_update", lambda: looked.append(True))

    app.check_for_update()

    assert looked == []


def test_a_failed_update_check_is_silent(app, monkeypatch: pytest.MonkeyPatch) -> None:
    """An unreachable GitHub must not interrupt a session that otherwise works."""
    from pharmparser.update import UpdateError

    shown: list[object] = []
    monkeypatch.setattr("pharmparser.update.running_frozen", lambda: True)
    monkeypatch.setattr("pharmparser.update.clean_superseded", lambda *a, **k: None)

    def unreachable() -> None:
        raise UpdateError("no network")

    monkeypatch.setattr("pharmparser.update.available_update", unreachable)
    monkeypatch.setattr(app, "offer_update", lambda release: shown.append(release))

    app.check_for_update()
    for _ in range(50):
        app.update()
        time.sleep(0.01)

    assert shown == []


class _Answer:
    def __init__(self, answer: str) -> None:
        self._answer = answer

    def get(self) -> str:
        return self._answer


def test_closing_with_an_invalid_row_asks_before_dropping_the_edits(
    app, config_file: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    before = config_file.read_text(encoding="utf-8")
    type_into(app.current_profile.entries[0].url, "https://tabletka.by/pharmacies/Not_A_Slug")
    app.current_profile.validate()
    monkeypatch.setattr("pharmparser.ui.app.CTkMessagebox", lambda **kwargs: _Answer("Вернуться"))

    app.on_closing()

    assert app.winfo_exists()
    assert config_file.read_text(encoding="utf-8") == before


def test_an_offered_update_installs_only_when_accepted(app, monkeypatch: pytest.MonkeyPatch) -> None:
    from pharmparser.update import Release

    installed: list[object] = []
    monkeypatch.setattr(app, "install_update", lambda release: installed.append(release))
    release = Release(
        version="9.9.9",
        tag="v9.9.9",
        page_url="https://github.com/Roman-Andr/pharmparser/releases",
        asset_name="pharmparser-9.9.9-windows-x64.exe",
        asset_url="https://github.com/x",
        checksums_url="https://github.com/y",
    )

    app.offer_update(release)
    assert installed == []
    assert "9.9.9" in (app.toasts.message or "")
