"""The window: layout, callbacks and feedback. No business logic.

Everything the app *does* lives in :class:`~pharmparser.controller.Controller`;
this module only draws it and marshals results back onto the main thread.

Layout: a sidebar (profiles, preferences) beside a main column (the selected
profile's name, its pharmacy cards, and a footer with status, progress and the
primary action). Feedback that needs no answer arrives as a toast.
"""

from __future__ import annotations

import logging
from pathlib import Path
from threading import Thread
from typing import Any

from CTkMessagebox import CTkMessagebox
from customtkinter import (
    CTk,
    CTkButton,
    CTkEntry,
    CTkFrame,
    CTkLabel,
    CTkProgressBar,
    CTkScrollableFrame,
    CTkSegmentedButton,
    CTkSwitch,
    set_appearance_mode,
)

from .. import __version__, update
from ..config import AppConfig, ConfigError, PharmacyEntry, config_path
from ..config import Profile as ProfileConfig
from ..config.ui_state import Appearance, UiState, load_ui_state, save_ui_state, ui_state_path
from ..config.validation import rename_problem
from ..controller import Controller
from ..platform_ import open_file
from ..scraping import NoPharmaciesError, ScrapeError
from ..update import Release, UpdateError
from . import theme
from .entry import Entry
from .profile import Profile
from .profile_selector import ProfileSelector
from .theme import Fonts
from .widgets import ConfirmButton, Toaster

logger = logging.getLogger(__name__)

EXPECTED_FAILURES = (ConfigError, NoPharmaciesError, ScrapeError)
"""Errors with a message worth showing the user verbatim."""

UPDATE_CHECK_DELAY_MS = 1500
"""Let the window finish drawing before any of this touches the network."""

APPEARANCES: dict[str, Appearance] = {"Тёмная": "dark", "Светлая": "light"}

PARSE_LABEL = "Собрать цены"
FOOTER_HEIGHT = 76


def plural(count: int, one: str, few: str, many: str) -> str:
    """Russian plural agreement: 1 аптека, 2 аптеки, 5 аптек."""
    if count % 10 == 1 and count % 100 != 11:
        return one
    if 2 <= count % 10 <= 4 and not 12 <= count % 100 <= 14:
        return few
    return many


def pharmacies(count: int) -> str:
    return f"{count} {plural(count, 'аптека', 'аптеки', 'аптек')}"


class App(CTk):
    """The main window.

    ``self.config`` is deliberately *not* used for application state: it is
    ``tkinter.Misc.config``, the alias of ``configure``, and shadowing it made any
    call to it raise ``TypeError: 'str' object is not callable`` (B3).
    """

    def __init__(
        self,
        config: AppConfig | None = None,
        config_file: Path | None = None,
        controller: Controller | None = None,
        check_for_updates: bool = True,
    ) -> None:
        if controller is not None:
            self.controller = controller
        elif config is not None:
            self.controller = Controller(config, config_file or config_path())
        else:
            self.controller = Controller.load(config_file)

        self.ui_state_file = ui_state_path(self.controller.config_file)
        self.ui_state = load_ui_state(self.ui_state_file)
        set_appearance_mode(self.ui_state.appearance)

        super().__init__(fg_color=theme.BG)
        self.title("PharmParser")
        self.geometry("1120x700")
        self.minsize(860, 520)

        self.fonts = Fonts.create()
        self.processing = False
        self.last_report: Path | None = None
        self._run_cards: dict[str, Entry] = {}
        self._run_total = 0
        self._run_done = 0

        self.grid_columnconfigure(2, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_sidebar()
        CTkFrame(self, width=1, corner_radius=0, fg_color=theme.BORDER).grid(row=0, column=1, sticky="ns")
        self._build_main()
        self.toasts = Toaster(self, self.fonts, bottom_offset=FOOTER_HEIGHT)

        self.profiles: list[Profile] = [self._make_profile(profile) for profile in self.controller.profiles]
        self.current_profile: Profile | None = None
        names = [profile.name for profile in self.profiles]
        self.select_profile(self.ui_state.last_profile if self.ui_state.last_profile in names else names[0])

        self._bind_shortcuts()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

        if check_for_updates:
            self.after(UPDATE_CHECK_DELAY_MS, self.check_for_update)

    # -- layout ----------------------------------------------------------------

    def _build_sidebar(self) -> None:
        sidebar = CTkFrame(self, width=theme.SIDEBAR_WIDTH, corner_radius=0, fg_color=theme.SIDEBAR)
        sidebar.grid(row=0, column=0, sticky="nsw")
        sidebar.grid_propagate(False)
        sidebar.grid_columnconfigure(0, weight=1)
        sidebar.grid_rowconfigure(2, weight=1)

        brand = CTkFrame(sidebar, fg_color="transparent")
        brand.grid(row=0, column=0, sticky="ew", padx=20, pady=(22, 18))
        CTkLabel(
            brand,
            text="P",
            width=36,
            height=36,
            corner_radius=10,
            fg_color=theme.ACCENT,
            text_color=theme.ON_ACCENT,
            font=self.fonts.heading,
        ).pack(side="left")
        titles = CTkFrame(brand, fg_color="transparent")
        titles.pack(side="left", padx=(10, 0))
        CTkLabel(titles, text="PharmParser", font=self.fonts.heading, text_color=theme.TEXT, height=18).pack(
            anchor="w"
        )
        CTkLabel(titles, text="цены на tabletka.by", font=self.fonts.small, text_color=theme.MUTED, height=16).pack(
            anchor="w"
        )

        header = CTkFrame(sidebar, fg_color="transparent")
        header.grid(row=1, column=0, sticky="ew", padx=(20, 14), pady=(4, 4))
        CTkLabel(header, text="ПРОФИЛИ", font=self.fonts.caption, text_color=theme.FAINT).pack(side="left")
        CTkButton(
            header,
            text="+",
            width=28,
            height=28,
            corner_radius=theme.RADIUS_SMALL,
            fg_color="transparent",
            hover_color=theme.SURFACE_HOVER,
            text_color=theme.MUTED,
            font=self.fonts.body_bold,
            command=self.add_profile,
        ).pack(side="right")

        self.selector = ProfileSelector(sidebar, self.fonts, on_select=self.select_profile)
        self.selector.grid(row=2, column=0, sticky="nsew", padx=(10, 6))

        settings = CTkFrame(sidebar, fg_color="transparent")
        settings.grid(row=3, column=0, sticky="ew", padx=20, pady=(12, 18))
        CTkFrame(settings, height=1, fg_color=theme.BORDER).pack(fill="x", pady=(0, 16))

        self.cache_switch = CTkSwitch(
            settings,
            text="Брать цены из кэша",
            font=self.fonts.body,
            text_color=theme.TEXT,
            progress_color=theme.ACCENT,
            button_color=theme.SURFACE,
            button_hover_color=theme.SURFACE,
            fg_color=theme.BORDER_STRONG,
            switch_width=38,
            switch_height=20,
            command=self._preferences_changed,
        )
        if self.ui_state.use_cache:
            self.cache_switch.select()
        self.cache_switch.pack(anchor="w")
        CTkLabel(
            settings,
            text="Повторный отчёт без запросов к сайту",
            font=self.fonts.small,
            text_color=theme.MUTED,
            height=16,
        ).pack(anchor="w", padx=(48, 0), pady=(0, 16))

        CTkLabel(settings, text="ТЕМА", font=self.fonts.caption, text_color=theme.FAINT).pack(anchor="w", pady=(0, 6))
        self.appearance = CTkSegmentedButton(
            settings,
            values=list(APPEARANCES),
            height=30,
            corner_radius=theme.RADIUS_SMALL,
            font=self.fonts.small,
            fg_color=theme.SURFACE_HOVER,
            selected_color=theme.SURFACE,
            selected_hover_color=theme.SURFACE,
            unselected_color=theme.SURFACE_HOVER,
            unselected_hover_color=theme.BORDER,
            text_color=theme.TEXT,
            command=self._appearance_changed,
        )
        self.appearance.set(next(k for k, v in APPEARANCES.items() if v == self.ui_state.appearance))
        self.appearance.pack(fill="x")

        CTkLabel(
            settings, text=f"Версия {__version__}", font=self.fonts.small, text_color=theme.FAINT, height=16
        ).pack(anchor="w", pady=(16, 0))

    def _build_main(self) -> None:
        main = CTkFrame(self, corner_radius=0, fg_color=theme.BG)
        main.grid(row=0, column=2, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)

        header = CTkFrame(main, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=theme.PAD, pady=(theme.PAD, 12))
        header.grid_columnconfigure(0, weight=1)

        self._title_hover = self._title_focus = False
        self.title_field = CTkEntry(
            header,
            font=self.fonts.title,
            height=40,
            border_width=1,
            corner_radius=theme.RADIUS_SMALL,
            fg_color=theme.BG,
            border_color=theme.BG,
            text_color=theme.TEXT,
        )
        self.title_field.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        self.title_field.bind("<Return>", lambda _e: self.focus_set())
        self.title_field.bind("<FocusOut>", lambda _e: self.rename_profile(self.title_field.get()))
        self.title_field.bind("<Escape>", lambda _e: self._reset_title(focus_away=True))
        self.title_field.bind("<Enter>", lambda _e: self._paint_title(hover=True))
        self.title_field.bind("<Leave>", lambda _e: self._paint_title(hover=False))
        self.title_field.bind("<FocusIn>", lambda _e: self._paint_title(focus=True), add="+")
        self.title_field.bind("<FocusOut>", lambda _e: self._paint_title(focus=False), add="+")

        self.delete_profile_button = ConfirmButton(
            header,
            text="Удалить профиль",
            armed_text="Точно удалить?",
            command=self.remove_profile,
            timeout_ms=5_000,
            height=34,
            corner_radius=theme.RADIUS_SMALL,
            border_width=1,
            border_color=theme.BORDER,
            font=self.fonts.small,
        )
        self.delete_profile_button.grid(row=0, column=1, sticky="e")

        self.subtitle = CTkLabel(header, text="", font=self.fonts.body, text_color=theme.MUTED, anchor="w")
        self.subtitle.grid(row=1, column=0, columnspan=2, sticky="w", padx=(12, 0))

        self.list_frame = CTkScrollableFrame(
            main,
            fg_color="transparent",
            scrollbar_button_color=theme.BORDER,
            scrollbar_button_hover_color=theme.BORDER_STRONG,
        )
        self.list_frame.grid(row=1, column=0, sticky="nsew", padx=(theme.PAD - 6, theme.PAD - 12), pady=(0, 8))

        footer = CTkFrame(main, height=FOOTER_HEIGHT, corner_radius=0, fg_color=theme.SURFACE)
        footer.grid(row=2, column=0, sticky="ew")
        footer.grid_propagate(False)
        footer.grid_columnconfigure(0, weight=1)
        footer.grid_rowconfigure((0, 3), weight=1)
        CTkFrame(footer, height=1, corner_radius=0, fg_color=theme.BORDER).place(relx=0, rely=0, relwidth=1)

        self.status = CTkLabel(footer, text="", font=self.fonts.body, text_color=theme.TEXT, anchor="w")
        self.status.grid(row=1, column=0, sticky="ew", padx=(theme.PAD, 12))
        self.progress = CTkProgressBar(
            footer, height=6, corner_radius=3, fg_color=theme.BORDER, progress_color=theme.ACCENT
        )

        self.open_button = CTkButton(
            footer,
            text="Открыть отчёт",
            height=40,
            width=150,
            corner_radius=theme.RADIUS_SMALL,
            border_width=1,
            border_color=theme.BORDER_STRONG,
            fg_color="transparent",
            hover_color=theme.SURFACE_HOVER,
            text_color=theme.TEXT,
            font=self.fonts.button,
            command=self.open_report,
        )
        self.parse_button = CTkButton(
            footer,
            text=PARSE_LABEL,
            height=40,
            width=170,
            corner_radius=theme.RADIUS_SMALL,
            fg_color=theme.ACCENT,
            hover_color=theme.ACCENT_HOVER,
            text_color=theme.ON_ACCENT,
            text_color_disabled=theme.ON_ACCENT,
            font=self.fonts.button,
            command=self.click,
        )
        self.parse_button.grid(row=0, column=2, rowspan=4, padx=(0, theme.PAD))

    def _bind_shortcuts(self) -> None:
        self.bind("<F5>", lambda _e: self.click())
        self.bind("<Control-Return>", lambda _e: self.click())

        def control_key(event: Any) -> None:
            # Matched by keysym in both layouts: with a Russian layout active, Tk
            # reports Ctrl+N as Cyrillic_te, and a plain <Control-n> never fires.
            if event.keysym.lower() in ("n", "cyrillic_te"):
                self.add_entry()

        self.bind("<Control-KeyPress>", control_key)

    # -- profiles --------------------------------------------------------------

    def _make_profile(self, config: ProfileConfig) -> Profile:
        return Profile(self.list_frame, config, self.fonts, on_change=self._refresh)

    def _profile(self, name: str | None) -> Profile | None:
        return next((profile for profile in self.profiles if profile.name == name), None)

    def select_profile(self, name: str | None) -> None:
        selected = self._profile(name)
        if selected is None or selected is self.current_profile:
            return
        if self.current_profile is not None:
            self.current_profile.hide()
        self.current_profile = selected
        selected.display()
        self.list_frame._parent_canvas.yview_moveto(0)  # CTk exposes no public scroll API
        self.delete_profile_button.disarm()
        self._reset_title()
        self._refresh()

    def add_profile(self) -> None:
        name = Controller.next_profile_name(profile.name for profile in self.profiles)
        self.profiles.append(self._make_profile(ProfileConfig(name=name)))
        self.select_profile(name)
        self.title_field.focus_set()
        self.title_field.select_range(0, "end")

    def remove_profile(self) -> None:
        if self.current_profile is None or len(self.profiles) < 2 or self.processing:
            return
        removed = self.current_profile
        index = self.profiles.index(removed)
        self.profiles.remove(removed)
        self.current_profile = None
        removed.destroy()
        self.select_profile(self.profiles[min(index, len(self.profiles) - 1)].name)
        self.toasts.show(f"Профиль «{removed.name}» удалён")

    def rename_profile(self, new_name: str) -> None:
        profile = self.current_profile
        if profile is None:
            return
        name = new_name.strip()
        if name == profile.name:
            self._reset_title()
            return
        problem = rename_problem(name, (p.name for p in self.profiles if p is not profile))
        if problem is not None:
            self._reset_title()
            self.toasts.show(problem, "error")
            return
        profile.name = name
        self._reset_title()
        self._refresh()

    def _reset_title(self, focus_away: bool = False) -> None:
        self.title_field.delete(0, "end")
        if self.current_profile is not None:
            self.title_field.insert(0, self.current_profile.name)
        if focus_away:
            self.focus_set()

    def _paint_title(self, *, hover: bool | None = None, focus: bool | None = None) -> None:
        """The profile name reads as a heading, and shows it is editable on hover."""
        if hover is not None:
            self._title_hover = hover
        if focus is not None:
            self._title_focus = focus
        colour = theme.ACCENT if self._title_focus else theme.BORDER if self._title_hover else theme.BG
        self.title_field.configure(border_color=colour)

    # -- entries ---------------------------------------------------------------

    def add_entry(self) -> None:
        if self.current_profile and not self.processing:
            self.current_profile.add_entry()
            self.after_idle(lambda: self.list_frame._parent_canvas.yview_moveto(1))

    def delete_entry(self) -> None:
        if self.current_profile and not self.processing:
            self.current_profile.delete_entry()

    # -- status ----------------------------------------------------------------

    def _refresh(self) -> None:
        """Repaint everything derived from the profiles: sidebar, subtitle, footer."""
        if not hasattr(self, "profiles") or self.current_profile is None:
            return
        self.selector.render(
            [(profile.name, profile.summary.ready) for profile in self.profiles], self.current_profile.name
        )
        summary = self.current_profile.summary
        parts = [pharmacies(summary.total)] if summary.total else ["Нет аптек"]
        if summary.total and summary.ready != summary.total:
            parts.append(f"готово к сбору: {summary.ready}")
        self.subtitle.configure(text="  ·  ".join(parts))
        self.delete_profile_button.configure(state="normal" if len(self.profiles) > 1 else "disabled")

        if self.processing:
            return
        if summary.invalid:
            self._set_status(
                f"Исправьте {summary.invalid} {plural(summary.invalid, 'строку', 'строки', 'строк')}, "
                "отмеченные красным",
                theme.DANGER,
            )
        elif not summary.ready:
            self._set_status("Добавьте аптеку с названием и ссылкой", theme.MUTED)
        else:
            reference = self.current_profile.ready_entries()[0].get_text().strip()
            self._set_status(f"Готово: {pharmacies(summary.ready)}, эталон — {reference}", theme.TEXT)
        self._set_parse_enabled(not summary.invalid and summary.ready > 0)

    def _set_parse_enabled(self, enabled: bool) -> None:
        """CTk does not grey a disabled button out, so it is repainted here."""
        self.parse_button.configure(
            state="normal" if enabled else "disabled",
            fg_color=theme.ACCENT if enabled else theme.SURFACE_HOVER,
            text_color_disabled=theme.ON_ACCENT if self.processing else theme.FAINT,
        )

    def _set_status(self, text: str, colour: theme.Colour) -> None:
        self.status.configure(text=text, text_color=colour)

    # -- parsing ---------------------------------------------------------------

    def click(self) -> None:
        if self.processing or self.current_profile is None:
            return
        summary = self.current_profile.validate()
        if summary.invalid or not summary.ready:
            return
        self.processing = True

        profile = self.current_profile.to_config()
        use_cache = self.cache_switch.get() == 1
        self._autosave()

        self._run_cards = {entry.get_text().strip(): entry for entry in self.current_profile.ready_entries()}
        self._run_total = len(self._run_cards)
        self._run_done = 0
        for entry in self._run_cards.values():
            entry.set_run_state("pending")
        self.current_profile.set_locked(True)
        self.toasts.dismiss()

        self.parse_button.configure(state="disabled", text="Сбор…", text_color_disabled=theme.ON_ACCENT)
        self.open_button.grid_remove()
        self._set_status("Собираю цены…", theme.TEXT)
        self._show_progress(determinate=False)

        Thread(target=self._run, args=(profile, use_cache), daemon=True, name="parse").start()

    def _run(self, profile: ProfileConfig, use_cache: bool) -> None:
        """Worker thread.

        Never touches a widget: progress, results and errors are handed back to
        the main thread with ``self.after`` (B5 — Tkinter is not thread-safe).
        """

        def progressed(entry: PharmacyEntry, error: BaseException | None) -> None:
            self.after(0, self._progressed, entry.name, None if error is None else str(error))

        try:
            path = self.controller.run(profile, use_cache, on_progress=progressed)
        except EXPECTED_FAILURES as error:
            self.after(0, self._failed, str(error))
        except Exception as error:
            logger.exception("Parsing failed")
            self.after(0, self._failed, f"{type(error).__name__}: {error}")
        else:
            self.after(0, self._succeeded, path)

    def _progressed(self, name: str, error: str | None) -> None:
        self._run_done += 1
        card = self._run_cards.get(name)
        if card is not None and card.winfo_exists():
            card.set_run_state("done" if error is None else "failed", error or "")
        if self._run_done == 1:
            self._show_progress(determinate=True)
        self.progress.set(self._run_done / max(1, self._run_total))
        if self._run_done >= self._run_total:
            self._set_status("Формирую отчёт…", theme.TEXT)
        else:
            self._set_status(f"Собрано {self._run_done} из {self._run_total}…", theme.TEXT)

    def _succeeded(self, path: Path) -> None:
        self._finish(failed=False)
        self.last_report = path
        self.open_button.grid(row=0, column=1, rowspan=4, padx=(0, 10))
        self._set_status(f"Отчёт сохранён: {path.name}", theme.SUCCESS)
        self.toasts.show(
            f"Отчёт готов — {path.name}", "success", action=("Папка", lambda: open_file(path.parent))
        )
        open_file(path)

    def _failed(self, message: str) -> None:
        self._finish(failed=True)
        self._set_status("Не удалось собрать цены", theme.DANGER)
        self.toasts.show(message, "error")

    def _finish(self, failed: bool) -> None:
        self.processing = False
        self._hide_progress()
        self.parse_button.configure(text=PARSE_LABEL)
        if self.current_profile is not None:
            self.current_profile.set_locked(False)
        # Ticks stay up to show what was collected; a pending mark that never
        # resolved (the run failed elsewhere) would only mislead.
        for entry in self._run_cards.values():
            if entry.winfo_exists() and (entry.run_state == "pending" or not failed):
                entry.set_run_state(None)
        self._run_cards = {}
        self._refresh()

    def open_report(self) -> None:
        if self.last_report is not None:
            open_file(self.last_report)

    # -- progress bar ----------------------------------------------------------

    def _show_progress(self, determinate: bool) -> None:
        self.progress.stop()
        if determinate:
            self.progress.configure(mode="determinate")
            self.progress.set(0)
        else:
            self.progress.configure(mode="indeterminate")
            self.progress.start()
        self.progress.grid(row=2, column=0, sticky="ew", padx=(theme.PAD, 24), pady=(6, 0))

    def _hide_progress(self) -> None:
        self.progress.stop()
        self.progress.grid_remove()

    # -- updates ---------------------------------------------------------------

    def check_for_update(self) -> None:
        """Ask GitHub, off the main thread, whether a newer release exists.

        Nothing is installed without being asked for, and nothing here is allowed to
        interrupt a session that is otherwise working: an unreachable GitHub, a rate
        limit or an unreadable release all end at a log line.
        """
        if not update.running_frozen():
            logger.debug("Running from source; skipping the update check")
            return

        update.clean_superseded()  # tidy away the binary a previous update replaced

        def look() -> None:
            try:
                release = update.available_update()
            except UpdateError as error:
                logger.info("Update check failed: %s", error)
                return
            if release is not None:
                self.after(0, self.offer_update, release)

        Thread(target=look, daemon=True, name="update-check").start()

    def offer_update(self, release: Release) -> None:
        """Main thread: mention it, and install only if they say so."""
        self.toasts.show(
            f"Доступна версия {release.version} (у вас {update.current_version()})",
            "info",
            action=("Обновить", lambda: self.install_update(release)),
        )

    def install_update(self, release: Release) -> None:
        if self.processing:
            self.toasts.show("Дождитесь окончания сбора, затем обновитесь", "error")
            return
        self.processing = True
        self._set_parse_enabled(False)
        self._set_status(f"Загружаю обновление {release.version}…", theme.TEXT)
        self._show_progress(determinate=False)

        def work() -> None:
            try:
                installed = update.install(update.download(release))
            except (UpdateError, OSError) as error:
                logger.warning("Update failed: %s", error)
                self.after(0, self._update_failed, str(error))
            else:
                self.after(0, self._restart, installed)

        Thread(target=work, daemon=True, name="update-install").start()

    def _restart(self, installed: Path) -> None:
        self._save_on_exit()
        update.restart(installed)

    def _update_failed(self, message: str) -> None:
        self.processing = False
        self._hide_progress()
        self._refresh()
        self.toasts.show(f"Не удалось обновиться: {message}", "error")

    # -- preferences -----------------------------------------------------------

    def _appearance_changed(self, label: str) -> None:
        set_appearance_mode(APPEARANCES[label])
        self._preferences_changed()

    def _preferences_changed(self) -> None:
        self.ui_state = UiState(
            appearance=APPEARANCES[self.appearance.get()],
            use_cache=self.cache_switch.get() == 1,
            last_profile=self.current_profile.name if self.current_profile else None,
        )
        save_ui_state(self.ui_state, self.ui_state_file)

    # -- persistence -----------------------------------------------------------

    def _invalid_profiles(self) -> list[Profile]:
        return [profile for profile in self.profiles if profile.summary.invalid]

    def _autosave(self) -> None:
        """Save quietly when every profile is valid; a failure only logs."""
        if self._invalid_profiles():
            return
        try:
            self.controller.save([profile.to_config() for profile in self.profiles])
        except Exception:
            logger.exception("Could not save %s", self.controller.config_file)

    def _save_on_exit(self) -> bool:
        """Save everything. Returns ``False`` if the window should stay open."""
        self._preferences_changed()
        if invalid := self._invalid_profiles():
            names = ", ".join(f"«{profile.name}»" for profile in invalid)
            answer = CTkMessagebox(
                title="Есть ошибки",
                message=f"В профилях {names} есть строки с ошибками, поэтому изменения не сохранятся.",
                icon="warning",
                option_1="Закрыть без сохранения",
                option_2="Вернуться",
            )
            return answer.get() == "Закрыть без сохранения"
        try:
            self.controller.save([profile.to_config() for profile in self.profiles])
        except Exception as error:
            logger.exception("Could not save %s", self.controller.config_file)
            CTkMessagebox(title="Не удалось сохранить", message=str(error), icon="warning")
        return True

    def on_closing(self) -> None:
        if self._save_on_exit():
            self.destroy()
