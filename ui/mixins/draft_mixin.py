# -*- coding: utf-8 -*-
"""Черновик сметы, автосохранение и история действий (Undo/Redo)."""
import os
import json
from datetime import datetime

from constants import AUTOSAVE_MODE_INTERVAL
from app_logging import get_logger
from ui.common import _user_suffix

logger = get_logger("app")


class DraftMixin:
    """Автосохранение состояния сметы и отмена/повтор действий."""

    def _draft_path(self):
        """Путь к файлу черновика сметы (попользовательский)."""
        return os.path.join(self.db_folder, f"smeta_draft_{_user_suffix()}.json")

    # =======================================================================
    # Черновик
    # =======================================================================
    def _autosave_event_enabled(self, event):
        """Проверяет, разрешено ли автосохранение для указанного события.

        В режиме «по времени» любое событие лишь помечает черновик изменённым,
        поэтому проверка считается пройденной. В режиме «по условиям» запись
        выполняется только для событий, включённых в настройках.

        Args:
            event (str): ключ события из constants.AUTOSAVE_EVENTS.

        Returns:
            bool: True, если автосохранение по этому событию разрешено.
        """
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            return True
        return bool(self.autosave_events.get(event, True))

    def _apply_autosave_settings(self):
        """Применяет настройки автосохранения: интервал и запуск таймера.

        В режиме «по времени» запускает периодический таймер, в режиме
        «по условиям» — останавливает его.
        """
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            interval_ms = max(1, int(self.autosave_interval_min)) * 60_000
            self._autosave_timer.setInterval(interval_ms)
            self._autosave_timer.start()
        else:
            self._autosave_timer.stop()

    def _autosave_tick(self):
        """Срабатывает по таймеру в режиме автосохранения «по времени».

        Пишет черновик, только если смета изменялась с момента последней записи.
        """
        if self.autosave_mode != AUTOSAVE_MODE_INTERVAL:
            return
        if not self._draft_dirty:
            return
        # Смета заблокирована (относится к другой базе) — не пишем черновик,
        # иначе смета чужой базы перезапишет черновик текущей базы.
        if getattr(self, "_smeta_locked", False):
            return
        if self._save_draft_now():
            self._status.showMessage(
                f"Черновик автосохранён (каждые {self.autosave_interval_min} мин)")

    def _save_draft(self, event="any"):
        """Откладывает автосохранение черновика с учётом настроек.

        В режиме «по условиям» запись планируется (с дебаунсом), только если
        событие ``event`` включено в настройках. В режиме «по времени» вызов
        лишь помечает черновик изменённым — файл пишет периодический таймер
        (``_autosave_tick``). Для немедленной записи (например, при явном
        сохранении или закрытии) используйте ``_save_draft_now()``.

        Args:
            event (str): ключ события из constants.AUTOSAVE_EVENTS.
        """
        if not self._autosave_event_enabled(event):
            return
        if self.autosave_mode == AUTOSAVE_MODE_INTERVAL:
            self._draft_dirty = True
            return
        self._draft_timer.start(self._DRAFT_DEBOUNCE_MS)

    def _save_draft_now(self):
        """Немедленно записывает черновик сметы в файл.

        Не пишет, если смета заблокирована (относится к другой базе):
        файл черновика общий (smeta_draft_<user>.json), и сохранение
        сметы чужой базы перезаписало бы черновик текущей базы.
        """
        self._draft_timer.stop()
        if getattr(self, "_smeta_locked", False):
            self._draft_dirty = False
            self._status.showMessage(
                "Смета относится к другой базе — черновик не сохранён")
            return False
        draft_path = self._draft_path()
        try:
            current_state = {
                'rows': [list(r) for r in self.smeta_rows],
                'title': self.smeta_title,
                'sections': list(self.sections),
                'extra': (self.extra_overhead1, self.extra_overhead2,
                          self.extra_lifting1, self.extra_lifting2,
                          self.extra_trash1, self.extra_trash2,
                          self.extra_betonopump1, self.extra_betonopump2),
                'local_edits': self._smeta_local_edits,
            }
            draft = {
                'current_state': current_state,
                'timestamp': datetime.now().isoformat(),
            }
            with open(draft_path, 'w', encoding='utf-8') as f:
                json.dump(draft, f, ensure_ascii=False, indent=2)
            self._draft_dirty = False
            return True
        except Exception as e:
            self._status.showMessage(f"Ошибка сохранения черновика: {e}")
            return False

    def _load_draft(self):
        """Загружает черновик сметы и запоминает его состояние на момент запуска.

        Снимок файла нужен для режима «Выйти без сохранения»: автосохранение
        пишет черновик при каждом изменении, поэтому без отката к снимку
        отмена сохранения не имела бы эффекта.
        """
        draft_path = self._draft_path()
        self._startup_draft_path = draft_path
        self._startup_draft_snapshot = None
        if not os.path.exists(draft_path):
            return
        try:
            with open(draft_path, 'rb') as f:
                self._startup_draft_snapshot = f.read()
        except Exception:
            # Не удалось прочитать — откат при выходе будет запрещён
            logger.exception("Не удалось прочитать черновик на старте: %s", draft_path)
            self._startup_draft_path = None
            return
        try:
            draft = json.loads(self._startup_draft_snapshot.decode('utf-8'))
            current = draft.get('current_state')
            if current is None:
                return
            self._restore_state(current)
            self._smeta_unsaved = False
            self._status.showMessage("Черновик восстановлен")
        except Exception as e:
            self._status.showMessage(f"Ошибка загрузки черновика: {e}")

    def _restore_startup_draft(self):
        """Откатывает файл черновика к состоянию на момент запуска приложения.

        Вызывается при закрытии окна, если пользователь выбрал «Выйти без
        сохранения». Если на старте файла черновика не было — он удаляется.
        При переключении базы снимок обновляется в _switch_database, поэтому
        откат всегда работает для текущей базы.
        """
        draft_path = self._draft_path()
        try:
            if self._startup_draft_snapshot is None:
                # Файла не было на старте — удаляем черновик
                if os.path.exists(draft_path):
                    os.remove(draft_path)
            else:
                with open(draft_path, 'wb') as f:
                    f.write(self._startup_draft_snapshot)
        except Exception as e:
            self._status.showMessage(f"Ошибка отката черновика: {e}")

    def _refresh_startup_draft_snapshot(self):
        """Обновляет снимок черновика для текущей базы данных.

        Вызывается при переключении базы: читает файл черновика новой базы
        (если он есть) в `_startup_draft_snapshot` и запоминает путь.
        Это обеспечивает корректную работу «Выйти без сохранения» после
        смены базы в том же сеансе.
        """
        draft_path = self._draft_path()
        self._startup_draft_path = draft_path
        self._startup_draft_snapshot = None
        if os.path.exists(draft_path):
            try:
                with open(draft_path, 'rb') as f:
                    self._startup_draft_snapshot = f.read()
            except Exception:
                # Не удалось прочитать — снимок остаётся None,
                # при выходе черновик будет удалён
                logger.exception("Не удалось прочитать снимок черновика: %s", draft_path)

    # =======================================================================
    # Undo / Redo
    # =======================================================================
    def _push_undo_state(self):
        """Сохраняет текущее состояние в undo-стек."""
        # Любое изменение сметы — несохранённые данные (до выгрузки в файл).
        self._smeta_unsaved = True
        state = {
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        }
        self._undo_stack.append(state)
        # Ограничиваем размер undo-стека настройкой undo_limit,
        # чтобы память не росла бесконечно
        if len(self._undo_stack) > self.undo_limit:
            self._undo_stack = self._undo_stack[-self.undo_limit:]
        self._redo_stack.clear()  # Очищаем redo-стек при новом действии

    def _undo(self):
        """Отменяет последнее действие со сметой (Ctrl+Z).

        Текущее состояние кладётся в redo-стек, затем восстанавливается
        верхнее состояние из undo-стека. Пустой стек — сообщение в статус-баре.
        """
        if not self._undo_stack:
            self._status.showMessage("Нечего отменять")
            return
        state = self._undo_stack.pop()
        self._redo_stack.append({
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        })
        self._restore_state(state)
        self._status.showMessage("Действие отменено (Ctrl+Z)")

    def _redo(self):
        """Повторяет ранее отменённое действие (Ctrl+Y).

        Зеркало _undo: текущее состояние кладётся в undo-стек, восстанавливается
        верхнее состояние из redo-стека. Пустой стек — сообщение в статус-баре.
        """
        if not self._redo_stack:
            self._status.showMessage("Нечего повторять")
            return
        state = self._redo_stack.pop()
        self._undo_stack.append({
            'rows': [list(r) for r in self.smeta_rows],
            'title': self.smeta_title,
            'sections': list(self.sections),
            'extra': (self.extra_overhead1, self.extra_overhead2,
                      self.extra_lifting1, self.extra_lifting2,
                      self.extra_trash1, self.extra_trash2,
                      self.extra_betonopump1, self.extra_betonopump2),
            'local_edits': self._smeta_local_edits,
        })
        self._restore_state(state)
        self._status.showMessage("Действие повторено (Ctrl+Y)")

    def _restore_state(self, state):
        """Восстанавливает состояние сметы из сохранённого словаря.

        Применяет сохранённые данные (строки сметы, название, разделы,
        дополнительные расходы) к текущему состоянию окна. Корректно
        обрабатывает как старые версии черновика (6 значений extra),
        так и новые (8 значений с бетононасосом).

        Args:
            state (dict): словарь состояния с ключами 'rows', 'title',
                'sections', 'extra'.
        """
        self.smeta_rows = [tuple(r) for r in state['rows']]
        self.smeta_title = state['title']
        self.sections = state['sections']
        self.title_edit.setText(self.smeta_title)
        extra = state['extra']
        self.extra_overhead1, self.extra_overhead2 = extra[0], extra[1]
        self.extra_lifting1, self.extra_lifting2 = extra[2], extra[3]
        self.extra_trash1, self.extra_trash2 = extra[4], extra[5]
        if len(extra) >= 8:
            self.extra_betonopump1, self.extra_betonopump2 = extra[6], extra[7]
        else:
            self.extra_betonopump1 = self.extra_betonopump2 = 0.0
        self._smeta_local_edits = bool(state.get('local_edits', False))
        self._update_extra_table()
        self._update_table_from_rows()
