"""Gửi mail hàng loạt qua Outlook, mỗi người kèm một file PDF riêng.

Đọc Excel/Word và dựng nội dung mail nằm ở app.core.mail_merge — file này chỉ
dựng giao diện và chạy vòng gửi.
"""
import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication

from app.core import config, mail_merge, outlook
from app_qt import widgets
from app_qt.base_tool import BaseTool
from app_qt.components.progress_dialog import ProgressDialog

_SECTION = "mail_merge"

_DEFAULTS = {"excel": "", "word": "", "cc": "", "from": "", "test": True}

_NO_KEYS = "Choose the Excel file to see the keys you can use in the Word template."

_MAX_LISTED = 10    # số dòng bị bỏ qua liệt kê trong hộp xác nhận


class MailMergeTool(BaseTool):
    name = "Mail Merge"
    description = "Send one personalised email per Excel row, each with its own PDF."
    icon = "📧"
    category = "Office"
    order = 8
    action_label = "Send"

    def build_body(self, parent):
        cfg = config.load(_SECTION, _DEFAULTS)
        self._sending = False

        self._excel = widgets.file_row(parent, "Excel file (.xlsx) — titles in row 1")
        self._keys = widgets.hint(parent, _NO_KEYS)
        self._keys.setTextFormat(Qt.PlainText)
        self._keys.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self._excel.widget.textChanged.connect(self._refresh_keys)

        self._word = widgets.file_row(parent, "Word template (.docx)")
        widgets.hint(
            parent,
            "Start one line with \"Subject:\" for the mail subject; the rest is the mail "
            "body and keeps its Word formatting. Type keys such as {MSNV} where values "
            "should go.")
        self._cc = widgets.text_row(parent, "CC (separate addresses with ;)")
        self._from = widgets.text_row(parent, "From", "Blank = default Outlook account")
        self._test = widgets.checkbox(parent, "Test: send only the first row")

        self._excel.set(cfg["excel"])
        self._word.set(cfg["word"])
        self._cc.set(cfg["cc"])
        self._from.set(cfg["from"])
        self._test.set(cfg["test"])

    def _refresh_keys(self):
        path = self._excel.get().strip()
        if not os.path.isfile(path):
            self._keys.setText(_NO_KEYS)
            return
        try:
            headers = mail_merge.read_headers(path)
        except Exception as exc:
            self._keys.setText(f"Couldn't read this file: {exc}")
            return
        self._keys.setText("  ".join("{" + h + "}" for h in headers)
                           or "Row 1 of this file is empty.")

    def run(self):
        if self._sending:
            self.error("Already sending", "Wait for the current batch to finish, or cancel it.")
            return
        excel, word = self._excel.get().strip(), self._word.get().strip()
        cc, account = self._cc.get().strip(), self._from.get().strip()
        test = self._test.get()
        config.save(_SECTION, {"excel": excel, "word": word, "cc": cc,
                               "from": account, "test": test})

        if not os.path.isfile(excel):
            self.error("Error", "Please choose a valid Excel file.")
            return
        if not os.path.isfile(word):
            self.error("Error", "Please choose a valid Word template.")
            return
        if not outlook.available():
            self.error("Error", "Outlook (with pywin32) is required to send emails.")
            return

        # Mở Word ngầm để đọc mẫu mất vài giây.
        QApplication.setOverrideCursor(Qt.WaitCursor)
        problem = None
        try:
            headers, rows = mail_merge.read_rows(excel)
            template = mail_merge.read_template(word)
        except Exception as exc:
            problem = exc
        finally:
            QApplication.restoreOverrideCursor()
        if problem is not None:
            self.error("Error", f"Couldn't read the files:\n{problem}")
            return
        bad = mail_merge.unknown_keys(template, headers)
        if bad:
            self.error("Unknown keys", "These keys in the Word template don't match any "
                       "Excel column. Nothing was sent.\n• " + "\n• ".join(bad))
            return

        if test:
            rows = rows[:1]
        ready, skipped = mail_merge.check_rows(rows)
        skip_lines = [f"Row {row.number}: {reason}" for row, reason in skipped]
        listed = "\n".join(skip_lines[:_MAX_LISTED])
        if len(skip_lines) > _MAX_LISTED:
            listed += f"\n(+{len(skip_lines) - _MAX_LISTED} more)"
        if not ready:
            self.error("Nothing to send", listed or "The Excel file has no data rows.")
            return

        total = len(ready)
        question = (f"Send 1 email to {ready[0].email}?" if total == 1
                    else f"Send {total} emails?")
        if skipped:
            question += f"\n\n{len(skipped)} row(s) skipped:\n{listed}"
        if not self.confirm("Mail Merge", question, ok_label="Send"):
            return

        def job(ctx):
            sent, failed = 0, []
            try:
                for line in skip_lines:
                    ctx.log(f"⏭ {line}")
                for row in ready:
                    if ctx.cancelled:
                        break
                    label = f"Row {row.number} — {row.email}"
                    try:
                        mail_merge.send_row(template, row, cc, account)
                        sent += 1
                        ctx.log(f"✓ {label}")
                    except Exception as exc:
                        failed.append(row.number)
                        ctx.log(f"✗ {label}: {exc}")
                    ctx.step()
            finally:
                self._sending = False
            return sent, failed

        def on_finish(dlg, result):
            sent, failed = result
            left = total - sent - len(failed)
            text = f"Sent {sent}/{total}."
            if failed:
                text += f" Failed rows: {', '.join(map(str, failed))}."
            if left:
                text += f" Cancelled — {left} not sent, from row {ready[-left].number} on."
            dlg.set_final_status(text)
            if sent:
                # Send() chỉ đặt mail vào Outbox; Outlook không mở thì mail nằm lại đó.
                dlg.log("\n👉 Keep Outlook open until its Outbox is empty — emails stay "
                        "there while Outlook is closed.")

        self._sending = True
        ProgressDialog(self._page, "Sending emails…", total=total,
                       subtitle=f"Sending {total} email(s) via Outlook").start(job, on_finish)
