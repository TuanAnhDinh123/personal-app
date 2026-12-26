"""Gửi mail hàng loạt qua Outlook, mỗi người kèm một file PDF riêng.

Đọc Excel/Word, xét trạng thái từng dòng và dựng nội dung mail nằm ở
app.core.mail_merge; nhớ ai đã được gửi nằm ở app.core.mail_merge_history. File
này chỉ dựng giao diện và chạy vòng gửi.
"""
import datetime
import os

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QCursor
from PySide6.QtWidgets import (
    QApplication, QDialog, QFrame, QHBoxLayout, QLabel, QScrollArea, QToolTip,
    QVBoxLayout, QWidget,
)

from app.core import config, debuglog, mail_merge, outlook
from app.core.mail_merge_history import SentHistory
from app_qt import dialogs, widgets
from app_qt.base_tool import BaseTool
from app_qt.components.flow_layout import FlowLayout
from app_qt.components.modal import ModalDialog
from app_qt.components.progress_dialog import ProgressDialog
from app_qt.components.table import DataTable
from app_qt.components.task import Task

_SECTION = "mail_merge"

_DEFAULTS = {"excel": "", "word": "", "cc": "", "from": "", "test_to": ""}

_NO_KEYS = "Choose the Excel file to see the keys you can use in the Word template."

_LOAD_DELAY_MS = 300        # chờ người dùng gõ xong đường dẫn rồi mới nạp
_KEY_ROWS = 2               # số hàng key hiện cùng lúc, nhiều hơn thì cuộn
_MAX_KEY_CHARS = 40

# Bề rộng tính cho cửa sổ nhỏ nhất: cột Status (giãn) phải luôn nhìn thấy.
_COLUMNS = [
    ("number", "Row", 44, "center"),
    ("name", "Name", 110, "w"),
    ("email", "Email", 145, "w"),
    ("pdf", "PDF", 95, "w"),
    ("status", "Status", 180, "w"),
]

_STATE_LABELS = [
    (mail_merge.READY, "ready"),
    (mail_merge.SENT, "already sent"),
    (mail_merge.CHECK, "to check"),
    (mail_merge.FAILED, "failed"),
    (mail_merge.NEED_FIXING, "need fixing"),
]


def _count(n, noun):
    return f"{n} {noun}{'' if n == 1 else 's'}"


class _KeyBar(QScrollArea):
    """Dải key {Tên cột}: tự xuống dòng, cao tối đa _KEY_ROWS hàng rồi cuộn để
    luôn chừa chỗ cho bảng. Bấm một key là copy."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setStyleSheet(
            "QScrollArea { background: transparent; border: none; }"
            "QScrollArea > QWidget { background: transparent; }")
        self._titles = None
        self.set_titles([])

    def set_titles(self, titles):
        if titles == self._titles:
            return
        self._titles = titles
        holder = QWidget()
        self._flow = FlowLayout(holder, spacing=6)
        for title in titles:
            key = "{" + title + "}"
            short = key if len(key) <= _MAX_KEY_CHARS else key[:_MAX_KEY_CHARS - 2] + "…}"
            chip = widgets.button(holder, short.replace("&", "&&"),
                                  command=lambda k=key: self._copy(k))
            chip.setObjectName("PromptChip")
            chip.setFocusPolicy(Qt.NoFocus)
            chip.setToolTip(f"Copy {key}")
            self._flow.addWidget(chip)
        self.setWidget(holder)
        holder.setAutoFillBackground(False)     # setWidget bật lên → nền xám hệ thống
        self.setVisible(bool(titles))
        self._fit()

    def _copy(self, key):
        QApplication.clipboard().setText(key)
        QToolTip.showText(QCursor.pos(), "Copied", self)

    def _fit(self):
        if not self._titles:
            return
        row = max(self._flow.itemAt(i).sizeHint().height()
                  for i in range(self._flow.count()))
        most = _KEY_ROWS * row + (_KEY_ROWS - 1) * 6
        self.setFixedHeight(min(self._flow.heightForWidth(self.width()), most))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._fit()

    def showEvent(self, e):
        super().showEvent(e)
        self._fit()         # QSS chỉ áp khi hiện ra, lúc đó mới biết cỡ thật của nút


class _TestDialog(ModalDialog):
    """Hỏi địa chỉ nhận mail thử."""

    def __init__(self, parent, address, about):
        super().__init__(parent, "sm")
        self.address = ""
        card, lay = self.build_shell("Send test to me")
        form = QWidget(card)
        self._edit = widgets.text_row(form, "Send the test to", "you@company.com")
        self._edit.set(address)
        self._edit.widget.returnPressed.connect(self._submit)
        widgets.hint(form, f"Uses the data of {about}. One email, subject starts with "
                           "[TEST], no CC. The person in the Excel file gets nothing "
                           "and is not marked as sent.")
        self._error = widgets.hint(form, "")
        self._error.hide()
        lay.addWidget(form)
        foot = QHBoxLayout()
        foot.addStretch(1)
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral",
                                      command=self.reject))
        foot.addWidget(widgets.button(card, "Send test", icon="mail",
                                      command=self._submit))
        lay.addLayout(foot)

    def _submit(self):
        address, wrong = mail_merge.split_cc(self._edit.get())
        if not address or wrong or ";" in address:
            self._error.setText("⚠ Enter exactly one email address.")
            self._error.show()
            return
        self.address = address
        self.accept()


class MailMergeTool(BaseTool):
    name = "Mail Merge"
    description = "Send one personalised email per Excel row, each with its own PDF."
    icon = "📧"
    category = "Office"
    order = 8
    fills_height = True

    # ------------------------------------------------------------ dựng trang
    def build(self, parent=None):
        self._listing = mail_merge.Listing([], [])
        self._history = SentHistory()
        self._templates = mail_merge.TemplateCache()
        self._failed = {}       # {(số dòng, mã gửi): lỗi} của lần gửi vừa rồi
        self._load_seq = 0      # lượt nạp mới nhất; kết quả lượt cũ về muộn thì bỏ
        self._loading = False
        self._tasks = set()     # giữ tham chiếu các luồng nền đang chạy
        self._progress = None

        card = widgets.Card(parent)
        self._page = card
        lay = QVBoxLayout(card)
        lay.setContentsMargins(22, 10, 22, 14)
        lay.setSpacing(6)

        left, right = self._two_columns(lay)
        self._excel = widgets.file_row(left, "Excel file (.xlsx)",
                                       file_filter="Excel (*.xlsx)")
        self._excel.widget.setPlaceholderText("Titles in row 1, with Email and Path columns")
        self._word = widgets.file_row(right, "Word template (.docx)",
                                      file_filter="Word (*.docx)")
        self._word.widget.setPlaceholderText('Needs a line starting with "Subject:"')

        left, right = self._two_columns(lay)
        self._cc = widgets.text_row(left, "CC (separate with ;)")
        self._from = widgets.model_select_row(
            right, "From", outlook.list_accounts, noun="accounts",
            empty_text="No accounts found in Outlook.", keep_blank=True)
        self._from.widget.lineEdit().setPlaceholderText("Blank = default Outlook account")

        self._keys = _KeyBar(card)
        lay.addWidget(self._keys)
        self._notice = widgets.hint(card, _NO_KEYS)
        self._notice.setTextFormat(Qt.PlainText)

        bar = QHBoxLayout()
        self._summary = QLabel("", card)
        self._summary.setObjectName("FieldLabel")
        bar.addWidget(self._summary, 1)
        self._reload_btn = widgets.button(card, "Reload", variant="neutral",
                                          icon="refresh", command=self._load_list)
        bar.addWidget(self._reload_btn)
        lay.addLayout(bar)

        self._table = DataTable(
            _COLUMNS, pk="number", stretch_key="status", checkable=True,
            menu_actions=[
                ("Preview", self._preview, {"clicked": True}),
                ("Send test to me", self._send_test, {"clicked": True}),
                ("Open PDF", self._open_pdf, {"clicked": True}),
                None,
                ("Mark as not sent", self._mark_not_sent),
            ])
        self._table.setMinimumHeight(110)
        self._table.model().tooltip_keys = {"name", "email", "pdf", "status"}
        self._table.model().dataChanged.connect(lambda *_: self._refresh_buttons())
        lay.addWidget(self._table, 1)

        actions = QHBoxLayout()
        actions.setContentsMargins(0, 4, 0, 0)
        self._send_btn = widgets.button(card, "", icon="mail", command=self.run)
        self._preview_btn = widgets.button(card, "Preview", variant="neutral",
                                           icon="search", command=self._preview)
        self._test_btn = widgets.button(card, "Send test to me", variant="neutral",
                                        icon="play", command=self._send_test)
        for btn in (self._send_btn, self._preview_btn, self._test_btn):
            actions.addWidget(btn)
        actions.addStretch(1)
        lay.addLayout(actions)

        self._timer = QTimer(card)
        self._timer.setSingleShot(True)
        self._timer.setInterval(_LOAD_DELAY_MS)
        self._timer.timeout.connect(self._load_list)

        cfg = config.load(_SECTION, _DEFAULTS)
        self._test_to = cfg["test_to"]
        self._cc.set(cfg["cc"])
        self._from.set(cfg["from"])
        self._excel.set(cfg["excel"])
        self._word.set(cfg["word"])
        self._show_rows()
        self._excel.widget.textChanged.connect(self._schedule_load)
        self._word.widget.textChanged.connect(self._schedule_load)
        self._load_list()

        app = QApplication.instance()
        if app is not None:
            app.aboutToQuit.connect(self._wait_for_tasks)
        return card

    def build_body(self, parent):
        pass

    @staticmethod
    def _two_columns(lay):
        row = QHBoxLayout()
        row.setSpacing(16)
        columns = QWidget(), QWidget()
        for column in columns:
            row.addWidget(column, 1, Qt.AlignTop)
        lay.addLayout(row)
        return columns

    # ------------------------------------------------------------ luồng nền
    def _start_task(self, fn, done, failed):
        task = Task(lambda _emit: fn(), self._page)
        task.signals.finished.connect(done)
        task.signals.failed.connect(failed)
        task.finished.connect(lambda: self._tasks.discard(task))
        self._tasks.add(task)
        task.start()

    def _wait_for_tasks(self):
        for task in list(self._tasks):
            task.wait(5000)

    def _in_background(self, note, fn, done):
        """Khóa trang, chạy `fn` ở luồng nền rồi gọi `done(kết quả)`; lỗi thì báo.

        Mở khóa TRƯỚC khi hiện hộp thoại: hộp thoại con của trang đang khóa cũng
        bị khóa theo.
        """
        summary = self._summary.text()
        self._summary.setText(note)
        self._page.setEnabled(False)
        QApplication.setOverrideCursor(Qt.BusyCursor)

        def unlock():
            QApplication.restoreOverrideCursor()
            self._page.setEnabled(True)
            self._summary.setText(summary)

        def on_done(result):
            unlock()
            done(result)

        def on_failed(message):
            unlock()
            debuglog.write(f"mail_merge: {message}")
            self.error("Error", message)

        self._start_task(fn, on_done, on_failed)

    # ------------------------------------------------------------ nạp bảng
    def _schedule_load(self, *_):
        """Đường dẫn vừa đổi: bảng cũ không còn đúng nên khóa ngay, chờ gõ xong
        mới nạp."""
        self._set_loading(True)
        self._timer.start()

    def _set_loading(self, on):
        self._loading = on
        self._table.setEnabled(not on)
        if on:
            self._load_seq += 1
            self._summary.setText("Loading…")
        self._refresh_buttons()

    def _load_list(self):
        self._timer.stop()
        self._set_loading(True)
        seq = self._load_seq
        excel, word = self._excel.get().strip(), self._word.get().strip()
        failed = dict(self._failed)

        def done(listing):
            if seq != self._load_seq:
                return
            self._listing = listing
            self._set_loading(False)
            self._show_rows()
            if listing.history_error:
                dialogs.warning(self._page, "Sending history", listing.history_error)

        def on_failed(message):
            done(mail_merge.Listing([], [], excel_error=f"Couldn't load the list: {message}"))

        self._start_task(
            lambda: mail_merge.load_list(excel, word, self._history, failed),
            done, on_failed)

    def _show_rows(self):
        listing = self._listing
        self._keys.set_titles(listing.headers)
        notices = [text for text in (listing.excel_error, listing.word_error) if text]
        if listing.bad_keys:
            notices.append("Keys in the Word template that don't match any Excel column: "
                           + ", ".join(listing.bad_keys))
        if not self._excel.get().strip():
            notices.append(_NO_KEYS)
        self._notice.setText("\n".join(
            f"⚠ {n}" if n != _NO_KEYS else n for n in notices))
        self._notice.setVisible(bool(notices))

        self._table.set_rows([{
            "number": item.row.number,
            "name": item.row.values[listing.name_key] if listing.name_key else "",
            "email": item.row.email,
            "pdf": os.path.basename(item.row.path.replace("\\", "/")),
            "status": item.status,
        } for item in listing.recipients])
        self._table.set_visible_keys(
            [c[0] for c in _COLUMNS if c[0] != "name" or listing.name_key])
        self._table.set_checked_ids(
            {i.row.number for i in listing.recipients if i.ticked_by_default})
        self._refresh_summary()
        self._refresh_buttons()

    def _refresh_statuses(self, ticked):
        """Ghi trạng thái mới lên bảng tại chỗ, giữ nguyên vị trí cuộn và dòng chọn."""
        items = self._by_number()
        for row in self._table.model().rows:
            row["status"] = items[row["number"]].status
        self._table.set_checked_ids(ticked)
        self._refresh_summary()
        self._refresh_buttons()

    def _refresh_summary(self):
        items = self._listing.recipients
        parts = []
        if items:
            parts.append(_count(len(items), "row"))
            for state, label in _STATE_LABELS:
                n = sum(item.state == state for item in items)
                if n:
                    parts.append(f"{n} {label}")
        elif self._listing.excel_stamp and not self._listing.excel_error:
            parts.append("The Excel file has no data rows.")
        self._summary.setText(" · ".join(parts))

    def _refresh_buttons(self):
        n = 0 if self._loading else len(self._to_send())
        self._send_btn.setText(f"Send {_count(n, 'email')}")
        self._send_btn.setEnabled(n > 0)
        has_rows = bool(self._listing.recipients) and not self._loading
        self._preview_btn.setEnabled(has_rows)
        self._test_btn.setEnabled(has_rows)
        self._reload_btn.setEnabled(not self._loading)

    # ------------------------------------------------------------ đọc lựa chọn
    def _by_number(self):
        return {item.row.number: item for item in self._listing.recipients}

    def _ticked(self):
        return {row["number"] for row in self._table.checked_rows()}

    def _to_send(self):
        """Các dòng đang tick VÀ gửi được, theo thứ tự trong Excel."""
        ticked = self._ticked()
        return [item for item in self._listing.recipients
                if item.can_send and item.row.number in ticked]

    def _pick_one(self, rows):
        """Dòng cho Preview / Send test: dòng bấm chuột phải, không thì dòng đang
        chọn, không thì dòng tick đầu tiên. None = không chạy được (đã báo)."""
        if rows:
            number = rows[0]["number"]
        else:
            number = self._table.selected_id()
            if number is None:
                ticked = self._table.checked_rows()
                if not ticked:
                    self.info("No row chosen", "Select a row in the list first.")
                    return None
                number = ticked[0]["number"]
        item = self._by_number()[number]
        if not item.can_send:
            self.error("Need fixing", f"Row {number}: {item.problem}")
            return None
        return item

    def _save_config(self):
        config.save(_SECTION, {
            "excel": self._excel.get().strip(), "word": self._word.get().strip(),
            "cc": self._cc.get().strip(), "from": self._from.get().strip(),
            "test_to": self._test_to})

    def _ready_to_run(self, check_word=False):
        """Kiểm tra chung trước Send / Preview / Send test. File đã đổi từ lúc nạp
        thì nạp lại bảng và dừng. Preview và Send test tự đọc lại Word nên chỉ
        xét Excel."""
        self._save_config()
        listing = self._listing
        excel = mail_merge.file_stamp(self._excel.get().strip())
        word = mail_merge.file_stamp(self._word.get().strip())
        if excel is None:
            self.error("Error", "Please choose a valid Excel file.")
        elif word is None:
            self.error("Error", "Please choose a valid Word template.")
        elif not outlook.available():
            self.error("Error", "Outlook (with pywin32) is required to send emails.")
        elif excel != listing.excel_stamp or (check_word and word != listing.word_stamp):
            self._reload_changed()
        else:
            return True
        return False

    def _reload_changed(self):
        self._load_list()
        self.info("Files changed", "The Excel or Word file has changed since the list was "
                  "loaded. Nothing was sent.\n\nThe list has been reloaded and the ticks "
                  "were reset — please review it, then try again.")

    # ------------------------------------------------------------ xem trước / gửi thử
    def _preview(self, rows=None):
        item = self._pick_one(rows)
        if item is None or not self._ready_to_run():
            return
        word, headers = self._word.get().strip(), self._listing.headers

        def work():
            _stamp, template = self._templates.get(word, headers)
            mail_merge.preview_row(template, item.row)

        self._in_background("Opening the preview in Outlook…", work, lambda _r: None)

    def _send_test(self, rows=None):
        item = self._pick_one(rows)
        if item is None or not self._ready_to_run():
            return
        if self._test_to:
            self._ask_test(item, self._test_to)
            return

        def first_account():
            try:
                return (outlook.list_accounts() or [""])[0]
            except Exception as exc:        # không điền sẵn được thì để người dùng gõ
                debuglog.exception("mail_merge: list_accounts", exc)
                return ""

        self._in_background("Looking up your Outlook account…", first_account,
                            lambda address: self._ask_test(item, address))

    def _ask_test(self, item, address):
        dlg = _TestDialog(self._page, address, f"row {item.row.number}")
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        to = self._test_to = dlg.address
        self._save_config()
        word, headers = self._word.get().strip(), self._listing.headers
        account = self._from.get().strip()

        def work():
            _stamp, template = self._templates.get(word, headers)
            mail_merge.send_test(template, item.row, to, account)

        self._in_background(
            "Sending the test…", work,
            lambda _r: dialogs.success(
                self._page, "Test sent", f"Test email sent to {to}.\n\n"
                "Keep Outlook open until its Outbox is empty."))

    # ------------------------------------------------------------ menu chuột phải
    def _open_pdf(self, rows):
        item = self._by_number()[rows[0]["number"]]
        try:
            if not item.row.path:
                raise OSError("no file path")
            widgets.open_path(item.row.path)
        except OSError as exc:
            self.error("Can't open the PDF", f"Row {item.row.number}: {exc}")

    def _mark_not_sent(self, rows):
        items = self._by_number()
        ids = {item.send_id for row in rows if (item := items[row["number"]]).sent}
        if not ids:
            self.info("Nothing to change", "None of these rows is marked as sent.")
            return
        try:
            self._history.remove(ids)
        except OSError as exc:
            self.error("Error", f"Couldn't update the sending history:\n{exc}")
            return
        for item in self._listing.recipients:
            if item.send_id in ids:
                item.sent = None
        self._refresh_statuses(self._ticked())

    # ------------------------------------------------------------ gửi
    def run(self):
        if self._loading or not self._to_send() or not self._ready_to_run(check_word=True):
            return
        cc, wrong = mail_merge.split_cc(self._cc.get())
        if wrong:
            self.error("Check the CC", "These CC entries are not email addresses:\n• "
                       + "\n• ".join(wrong))
            return
        word, headers = self._word.get().strip(), self._listing.headers

        def confirm(result):
            stamp, template = result
            # Đọc mẫu mất vài giây: Word hoặc Excel có thể vừa được lưu lại.
            if (stamp != self._listing.word_stamp or mail_merge.file_stamp(
                    self._excel.get().strip()) != self._listing.excel_stamp):
                self._reload_changed()
                return
            self._confirm_and_send(template, word, cc)

        self._in_background("Reading the Word template…",
                            lambda: self._templates.get(word, headers), confirm)

    def _confirm_and_send(self, template, word, cc):
        batch = self._to_send()
        account = self._from.get().strip()
        lines = [f"Send {_count(len(batch), 'email')}?", "",
                 f"From: {account or 'default Outlook account'}", f"CC: {cc or 'none'}"]
        sent_before = sum(bool(item.sent) for item in batch)
        to_check = sum(bool(item.warning) for item in batch)
        if sent_before or to_check:
            lines.append("")
        if sent_before:
            lines.append(f"⚠ {_count(sent_before, 'row')} already sent before")
        if to_check:
            lines.append(f"⚠ {_count(to_check, 'row')} with a Check warning")
        if self.confirm("Mail Merge", "\n".join(lines), ok_label="Send"):
            self._send(batch, template, word, cc, account)

    def _send(self, batch, template, word, cc, account):
        outcomes = {}       # {số dòng: (mã gửi, thời điểm) | câu báo lỗi}

        def job(ctx):
            for item in batch:
                if ctx.cancelled:
                    break
                label = f"Row {item.row.number} — {item.row.email}"
                try:
                    key = mail_merge.current_send_id(word, item.row)
                    mail_merge.send_row(template, item.row, cc, account)
                except Exception as exc:
                    outcomes[item.row.number] = (" ".join(str(exc).split())
                                                 or type(exc).__name__)
                    ctx.log(f"✗ {label}: {exc}")
                else:
                    when = datetime.datetime.now()
                    outcomes[item.row.number] = (key, when)
                    ctx.log(f"✓ {label}")
                    try:
                        self._history.add(key, when)
                    except Exception as exc:
                        debuglog.exception("mail_merge: ghi lịch sử gửi lỗi", exc)
                        ctx.log("⚠ The email above was sent, but this couldn't be saved to "
                                f"the sending history: {exc}. After you restart the app it "
                                "may show as not sent.")
                ctx.step()

        self._page.setEnabled(False)
        # Giữ tham chiếu tới khi xong: đóng cửa sổ tiến trình lúc mail cuối còn
        # đang gửi thì kết quả vẫn phải về được bảng.
        self._progress = ProgressDialog(
            self._page, "Sending emails…", total=len(batch),
            subtitle=f"Sending {_count(len(batch), 'email')} via Outlook")
        self._progress.start(job, lambda dlg, _r: self._on_sent(dlg, batch, outcomes))

    def _on_sent(self, dlg, batch, outcomes):
        self._page.setEnabled(True)
        ticked = self._ticked()
        sent, failed = 0, []
        for item in batch:
            number = item.row.number
            outcome = outcomes.get(number)
            if outcome is None:             # chưa tới lượt do Cancel
                continue
            self._failed.pop((number, item.send_id), None)
            if isinstance(outcome, str):
                failed.append(number)
                item.failed = outcome
                self._failed[(number, item.send_id)] = outcome
            else:
                sent += 1
                item.failed = ""
                item.send_id, item.sent = outcome
                ticked.discard(number)
        self._refresh_statuses(ticked)

        left = len(batch) - len(outcomes)
        text = f"Sent {sent}/{len(batch)}."
        if failed:
            text += f" Failed rows: {', '.join(map(str, failed))}."
        if left:
            text += f" Cancelled — {left} not sent."
        if failed or left:
            text += " Those rows stay ticked, so Send again only sends them."
        dlg.set_final_status(text)
        kept = self._history.take_broken()
        if kept:
            dlg.log(f"\n⚠ The sending history was damaged; it was kept as {kept} and a new "
                    "one was started.")
        if sent:
            # Send() chỉ đặt mail vào Outbox; Outlook không mở thì mail nằm lại đó.
            dlg.log("\n👉 Keep Outlook open until its Outbox is empty — emails stay "
                    "there while Outlook is closed.")
