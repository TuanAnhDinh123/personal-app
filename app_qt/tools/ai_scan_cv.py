"""Quét CV bằng AI (Gemini) → import thẳng vào bảng Candidates — bản PySide6.

JD dùng để chấm điểm KHÔNG chọn bằng tay: người dùng chọn VỊ TRÍ tuyển dụng, tool
lấy file JD đã gắn cho vị trí đó (`positions.jd_file_path` — mỗi vị trí đúng 1
JD, nhập ở Master Data → Positions).

Một lượt quét có ba chặng:
    1. KIỂM TRA TRÙNG trước khi gọi AI (luồng nền, chỉ đọc DB — xem
       `cv_screening.precheck_files`): file đã chấm cho đúng vị trí này thì bỏ
       qua; file trùng người trong pool (cùng file, email hoặc SĐT) thì hỏi HR
       bằng bảng "Already in the pool" — hỏi khi CHƯA giữ khóa DB dùng chung.
    2. QUÉT tuần tự (giữ khóa DB suốt lượt): mỗi CV xong là lưu + chuyển sang
       folder '…_scanned' ngay; gặp lỗi (hết hạn mức key free) thì dừng, bấm
       lại sẽ quét tiếp phần còn lại.
    3. Trùng CHỈ phát hiện được sau khi AI đọc (CV ảnh scan, email/SĐT AI đọc
       khác bước kiểm tra): không tự ghi vào ai, cuối lượt hỏi bằng cùng bảng.
       File chỉ rời thư mục gốc sau khi đã lưu hoặc xuất Excel.
Logic đọc JD / lưu kết quả dùng chung với Candidate Manager nằm ở
app.core.cv_screening; gọi Gemini ở app.core.ai_cv_scan.
"""
import os
import re
from datetime import date
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFileDialog, QHBoxLayout, QLabel, QWidget

from app.core import config, cv_repository as repo, cv_screening, settings, shared_db
from app.core.ai_cv_scan import (
    _call_gemini, _Cancelled, append_rows_to_excel, done_folder_for,
    flatten_result, move_to_done, resolve_done_target,
)
from app.core.cv_scan import _batch_from_folder
from app_qt import theme, widgets
from app_qt.base_tool import BaseTool
from app_qt.components import pool_dialog
from app_qt.components.cv_rename import RenameConfigDialog
from app_qt.components.pool_dialog import PoolMatchDialog, PositionCombo
from app_qt.components.progress_dialog import ProgressDialog

try:
    import openpyxl  # noqa: F401
    _OPENPYXL_OK = True
except ImportError:
    _OPENPYXL_OK = False

SECTION = "ai_scan_cv"
DEFAULTS = {"folder": "", "position_id": None, "extra_prompt": ""}

# Việc phải làm với từng file sau khi HR đã trả lời bảng cảnh báo.
_DO_NEW = "new"            # quét, lưu thành ứng viên mới (trừ khi AI đọc ra người đã có)
_DO_SEPARATE = "separate"  # quét, lưu thành ứng viên mới dù trùng liên hệ
_DO_SCREEN = "screen"      # quét, thêm vào người đã có trong pool
_DO_SCANNED = "scanned"    # không quét: đã chấm cho vị trí này → chỉ chuyển folder


def _folder_batch(folder):
    """Số batch từ tên thư mục CV: ưu tiên số đứng sau chữ "batch" ("2027 Batch 2"
    → 2); không có chữ đó thì lấy cụm số đầu tiên; không có số nào → None."""
    batch = _batch_from_folder(folder)
    if batch is not None:
        return batch
    m = re.search(r"\d+", os.path.basename(os.path.normpath(folder)))
    return int(m.group()) if m else None


class AiScanCvTool(BaseTool):
    name = "AI CV Scan"
    description = "Use Gemini to read PDFs, score fit against a JD, and import results to Database."
    icon = "🤖"
    category = "Recruitment"
    order = 20
    action_label = "Scan CVs with AI"
    action_style = "success"
    action_icon = "sparkles"

    def reload_data(self):
        self.cbo_pos.reload()

    def build_body(self, parent):
        cfg = config.load(SECTION, DEFAULTS)
        gen = settings.load()

        # Hàng đầu: tiêu đề mục + chip model AI nép phải.
        head = QWidget(parent)
        h = QHBoxLayout(head)
        h.setContentsMargins(0, 2, 0, 2)
        lbl = QLabel("Input / output")
        lbl.setObjectName("SectionLabel")
        h.addWidget(lbl)
        h.addStretch(1)
        chip = QLabel(f"🤖  {gen['ai_model']}")
        chip.setStyleSheet(
            f"background: {theme.PALETTE['--accent-soft']}; color: {theme.ACCENT};"
            "border-radius: 9px; padding: 4px 10px; font-weight: 700; font-size: 11px;")
        h.addWidget(chip, 0, Qt.AlignRight)
        parent.layout().addWidget(head)

        self.var_folder = widgets.file_row(parent, "CV folder (PDF/DOCX)", mode="folder")
        self.var_folder.set(cfg["folder"])

        # JD gắn theo VỊ TRÍ (mỗi vị trí đúng 1 JD) → chỉ cần chọn vị trí, file JD
        # lấy từ positions.jd_file_path.
        widgets.section_label(parent, "Position")
        repo.init_db()
        block, v = widgets._field_block(parent, "Choose a position (JD comes from the position)")
        self.cbo_pos = PositionCombo(block)
        v.addWidget(self.cbo_pos)
        self.cbo_pos.select_position(cfg["position_id"])
        widgets.hint(parent, "The AI reads this position's JD to score each CV's fit. "
                             "Add/edit positions & JD files under Master Data → Positions.")

        widgets.section_label(parent, "Extra instructions for the AI (optional)")
        self.extra_box = widgets.text_area(
            parent, "e.g. prefer English speakers, at least 2 years' experience…",
            value=cfg["extra_prompt"], height=7)

        widgets.hint(parent, "Before calling the AI, each CV is checked against the "
                             "talent pool: people already in the pool are shown with "
                             "their application history so you can decide what to do.")
        widgets.hint(parent, "Each CV that scans successfully is imported into the Candidates "
                             "database and moved to a '…_scanned' folder, so if it stops "
                             "midway you can click again to continue with the rest.")
        widgets.hint(parent, "Tip: use “Normalize file names” to batch-rename the CV files "
                             "in the folder ({code}_{Candidate name}) before scanning.")

    def extra_actions(self, parent):
        """Nút phụ: mở hộp chuẩn hóa tên file CV trước khi quét."""
        return [widgets.button(parent, "Normalize file names", variant="neutral",
                               icon="pencil", command=self._open_rename)]

    @staticmethod
    def _closed_last_time_note():
        """Câu báo vị trí dùng lần trước nay đã Closed ("" nếu không phải vậy) —
        ô Position khi đó để trống chứ không tự chọn vị trí khác."""
        pos_id = config.load(SECTION, DEFAULTS).get("position_id")
        pos = repo.get_position(pos_id) if pos_id not in (None, "") else None
        if pos is None or not cv_screening.is_position_closed(pos):
            return ""
        return (f'The position used last time ("{cv_screening.position_label(pos)}") '
                "is now Closed.\n")

    def _open_rename(self):
        RenameConfigDialog(self._page, self.var_folder.get().strip()).exec()

    def run(self):
        # Bọc toàn bộ để mọi lỗi bất ngờ hiện ra hộp thoại thay vì "im lặng".
        # (App chạy bằng pythonw.exe — không có console, traceback sẽ mất tăm.)
        try:
            self._run_impl()
        except Exception as exc:
            import traceback
            self.error("CV scan error",
                       f"{exc}\n\n———\n{traceback.format_exc()}")

    def _run_impl(self):
        if not _OPENPYXL_OK:
            self.error("Missing library", "openpyxl is required to export duplicates:\n  pip install openpyxl")
            return

        folder = self.var_folder.get().strip()
        extra = self.extra_box.get()
        pos = self.cbo_pos.current_row()

        gen = settings.load()
        api_key = gen.get("api_key", "").strip()
        model = gen.get("ai_model", "").strip() or settings.DEFAULTS["ai_model"]
        if not api_key:
            self.error("Missing API key",
                       "No Gemini API key configured.\n\nOpen ⚙️ Settings (bottom of the sidebar) to add one.")
            return
        if not folder or not os.path.isdir(folder):
            self.error("Missing folder", "Please choose the CV folder.")
            return
        if pos is None:
            self.error("No position selected",
                       self._closed_last_time_note() +
                       "Please choose a position to pull its JD from.\n\n"
                       "No positions yet? Go to Master Data → Positions "
                       "to add one with a JD file.")
            return
        try:
            jd, jd_hash = cv_screening.load_position_jd(pos)
        except cv_screening.JdError as exc:
            self.error(exc.title, exc.message)
            return

        files = sorted(p for p in Path(folder).iterdir()
                       if p.is_file() and p.suffix.lower() == ".pdf")
        if not files:
            self.info("No files",
                      "No CVs left to scan in this folder.\n\n"
                      "If you just finished, processed CVs were moved to the '…_scanned' folder.")
            return

        # Ghi NỐI vào section (không đè cả section) để không xóa mất các khóa
        # cũ như api_key/model từng lưu ở đây (settings đọc chung qua đó).
        saved = config.load(SECTION, {})
        saved.update({"folder": folder,
                      "position_id": pos["position_id"], "extra_prompt": extra})
        config.save(SECTION, saved)

        self._job = {
            "api_key": api_key, "model": model, "jd": jd, "jd_hash": jd_hash,
            "extra": extra, "position_id": pos["position_id"],
            "pos_title": cv_screening.position_label(pos),
            "folder": folder, "done_dir": done_folder_for(folder),
            "batch": _folder_batch(folder),
        }
        self._precheck(files)

    # ------------------------------------------- chặng 1: kiểm tra trùng pool
    def _precheck(self, files):
        """Băm + đọc text + so pool cho từng PDF ở luồng nền (không giữ khóa DB)."""
        job = self._job

        def work(ctx):
            return cv_screening.precheck_files(files, job["position_id"], ctx)

        def on_finish(dlg, result):
            if result["cancelled"]:
                dlg.set_final_status("Cancelled — nothing was scanned or changed.")
                return
            dlg.close()
            self._after_precheck(result["plans"])

        dlg = ProgressDialog(self._page, "Checking CVs against the talent pool…",
                             total=len(files),
                             subtitle=f"{len(files)} CVs · position: {job['pos_title']}")
        dlg.start(work, on_finish)

    def _after_precheck(self, plans):
        """Hỏi HR về các file trùng pool (nếu có), rồi bắt đầu quét."""
        pool = [p for p in plans if p["kind"] == cv_screening.KIND_POOL]
        if pool:
            answers = self._ask_pool(pool)
            if answers is None:
                self.info("Scan cancelled",
                          "Nothing was scanned and nothing changed — every CV is "
                          "still in the original folder.")
                return
            for plan, (action, cid) in zip(pool, answers):
                plan["action"], plan["candidate_id"] = action, cid

        work, kept = [], []
        for plan in plans:
            if plan["kind"] == cv_screening.KIND_SCANNED:
                plan["do"] = _DO_SCANNED
            elif plan["kind"] == cv_screening.KIND_NEW:
                plan["do"] = _DO_NEW
            elif plan["action"] == pool_dialog.SCREEN:
                plan["do"] = _DO_SCREEN
            elif plan["action"] == pool_dialog.SEPARATE:
                plan["do"] = _DO_SEPARATE
            else:
                kept.append(plan["name"])        # Skip: file ở lại thư mục gốc
                continue
            work.append(plan)
        if not work:
            self.info("Nothing to scan",
                      "Every CV was skipped — they're still in the original folder.")
            return
        self._scan(work, kept)

    def _pool_notes(self, candidate_ids, new_file):
        """{candidate_id: dòng cảnh báo vàng} — đơn ở vị trí đang quét sẽ ra sao.

        `new_file`: CV này là file MỚI (chưa lưu) — khi đó đơn đang mở mà khác
        năm hiện tại sẽ KHÔNG được dùng lại (xem cv_screening.save_scan_result).
        """
        job = self._job
        notes = {}
        for cid in candidate_ids:
            app = repo.open_application(cid, job["position_id"])
            if app is None:
                continue
            status = app["status"] or "no status"
            if new_file and repo.open_application_from_other_year(app):
                year = repo.application_year(app["application_id"])
                notes[cid] = (
                    f"Has an open {year} application for {job['pos_title']} "
                    f"({status}) — this CV starts a new application for "
                    f"{date.today().year}; the {year} application stays as it is.")
            else:
                notes[cid] = (f"Already has an open application for {job['pos_title']} "
                              f"({status}) — screening adds a new AI score to it; "
                              "no new application is created.")
        return notes

    def _pool_entries(self, items, allow_export=False):
        """Mục của bảng cảnh báo từ [(plan, data AI hoặc None, matches)]."""
        ids = {row["candidate_id"] for _p, _d, matches in items for row, _r in matches}
        history = repo.application_history(ids)
        entries = []
        for plan, data, matches in items:
            if data is not None:
                sub = "Read by the AI: " + _ai_summary(data)
            else:
                bits = [b for b in (plan["email"], plan["phone"]) if b]
                sub = ("Found in this CV: " + " · ".join(bits)) if bits else ""
            allowed = {pool_dialog.SCREEN, pool_dialog.SKIP}
            if plan["same_file_cv"] is None:
                allowed.add(pool_dialog.SEPARATE)
            if allow_export:
                allowed.add(pool_dialog.EXPORT)
            notes = self._pool_notes({row["candidate_id"] for row, _r in matches},
                                     new_file=plan["same_file_cv"] is None)
            entries.append({
                "label": plan["name"], "sub": sub, "matches": matches,
                "history": history, "allowed": allowed, "notes": notes,
            })
        return entries

    def _ask_pool(self, pool):
        """Bảng cảnh báo TRƯỚC khi gọi AI → [(action, candidate_id)] hoặc None."""
        job = self._job
        entries = self._pool_entries([(p, None, p["matches"]) for p in pool])
        return PoolMatchDialog(
            self._page, f"Already in the pool · {len(pool)}",
            f"These CVs match people already in the talent pool. Nothing has been "
            f"sent to the AI yet — choose what to do with each before scanning for "
            f"{job['pos_title']}.",
            entries, f"Screen & add to {job['pos_title']}",
            hint="Screen & add keeps every earlier application, interview and AI "
                 "score. The same CV file reuses the stored CV; a different file is "
                 "added as a new CV version. Skip leaves the file in the folder. "
                 "Cancel stops the whole scan.").run()

    # ------------------------------------------------------- chặng 2: quét AI
    def _scan(self, work, kept):
        job = self._job
        total = len(work)
        done_dir = job["done_dir"]

        def run(ctx):
            # Giữ khóa ghi của DB dùng chung SUỐT lượt quét: máy kia đang ghi
            # thì báo ngay (trước khi tốn lượt gọi AI nào), và giữa hai CV —
            # mỗi lượt gọi AI có thể lâu hơn ân hạn — khóa không bị nhả mất.
            with shared_db.session("a CV scan"):
                return scan_all(ctx)

        def move(ctx, p, target=None):
            try:
                move_to_done(p, done_dir, target=target)
            except Exception as exc:   # noqa: BLE001 — đã lưu rồi, chỉ báo
                ctx.log(f"⚠ Processed but couldn't move {p.name}: {exc}")

        def scan_all(ctx):
            res = {"saved": [], "late": [], "errors": [], "skipped": [],
                   "stopped_at": None, "cancelled": False}
            for i, plan in enumerate(work, start=1):
                if ctx.cancelled:
                    res["cancelled"] = True
                    break
                p = plan["path"]
                ctx.status(f"({i}/{total}) {p.name}")

                if plan["do"] == _DO_SCANNED:
                    ctx.log(f"⏭ {p.name} — already scored for {job['pos_title']}.")
                    res["skipped"].append(p.name)
                    move(ctx, p)
                    ctx.step()
                    continue
                # Hai file giống hệt nhau trong cùng thư mục: file sau trùng bản
                # CV file trước vừa lưu → bỏ qua, không tốn lượt gọi AI.
                if (plan["do"] != _DO_SCREEN and plan["digest"]
                        and repo.find_cv_by_hash(plan["digest"]) is not None):
                    ctx.log(f"⏭ {p.name} — this exact CV was already scanned.")
                    res["skipped"].append(p.name)
                    move(ctx, p)
                    ctx.step()
                    continue

                def on_retry(attempt, wait, reason, name=p.name):
                    ctx.log(f"… {name}: {reason} — retry {attempt} in {wait}s")

                try:
                    data = _call_gemini(job["api_key"], job["model"], job["jd"],
                                        p.read_bytes(), on_retry=on_retry,
                                        extra=job["extra"],
                                        should_cancel=lambda: ctx.cancelled)
                except _Cancelled:
                    # Bấm Hủy giữa chừng — CV này CHƯA xong, để lại cho lần sau.
                    ctx.log(f"✋ Cancelled while processing {p.name} (not saved).")
                    res["cancelled"] = True
                    break
                except Exception as exc:
                    # Lỗi (thường là hết hạn mức) → DỪNG ngay tại đây.
                    res["errors"].append(f"{p.name}: {exc}")
                    ctx.log(f"⛔ Stopped at {p.name}: {exc}")
                    res["stopped_at"] = p.name
                    break

                data.update({"file": p.name, "batch": job["batch"],
                             "file_hash": plan["digest"],
                             "scanned_at": repo.now_text(),
                             "cv_text": plan["text"]})
                # Tính TRƯỚC nơi file CV sẽ nằm sau khi quét (folder '…_scanned')
                # để ghi luôn đường dẫn đầy đủ vào DB.
                target = resolve_done_target(p, done_dir)
                data["cv_path"] = str(target)
                score = (data.get("evaluation") or {}).get("fit_score", "?")

                try:
                    if plan["do"] == _DO_NEW:
                        profile = data.get("profile") or {}
                        matches = repo.match_contacts(profile.get("email"),
                                                      profile.get("phone"))
                        if matches:
                            # AI đọc ra người đã có → KHÔNG tự ghi vào ai, hỏi
                            # cuối lượt; file ở lại thư mục gốc tới lúc đó.
                            res["late"].append((plan, data, matches))
                            ctx.log(f"⚠ {p.name} — looks like someone already in "
                                    "the pool; you'll be asked at the end.")
                            ctx.step()
                            continue
                        cv_screening.save_scan_result(
                            data, job["position_id"], job["model"], job["extra"],
                            job["jd_hash"])
                    elif plan["do"] == _DO_SEPARATE:
                        cv_screening.save_scan_result(
                            data, job["position_id"], job["model"], job["extra"],
                            job["jd_hash"])
                    elif plan["same_file_cv"] is not None:
                        # Cùng file đã lưu: dùng lại bản CV cũ, không đụng hồ sơ.
                        cv_screening.save_screening(
                            plan["candidate_id"], job["position_id"],
                            plan["same_file_cv"]["cv_id"], data.get("evaluation"),
                            job["model"], job["jd_hash"], job["extra"],
                            application_source=cv_screening.SOURCE_AUTO)
                    else:
                        # File khác của người đã có → thêm bản CV mới.
                        cv_screening.save_scan_result(
                            data, job["position_id"], job["model"], job["extra"],
                            job["jd_hash"], candidate_id=plan["candidate_id"])
                except Exception as exc:
                    res["errors"].append(f"{p.name}: {exc}")
                    ctx.log(f"⛔ DB write error: {exc}")
                    res["stopped_at"] = p.name
                    break

                verb = "added to the pool record" if plan["do"] == _DO_SCREEN else "saved"
                ctx.log(f"✅ {p.name} — score {score} ({verb})")
                move(ctx, p, target)
                res["saved"].append(p.name)
                ctx.step()
            return res

        def on_finish(dlg, res):
            saved, late, skipped = res["saved"], res["late"], res["skipped"]
            handled = len(saved) + len(late) + len(skipped)
            remaining = total - handled
            if kept:
                dlg.log(f"\n↩ Left {len(kept)} skipped CV(s) in the original folder.")
            if skipped:
                dlg.log(f"⏭ Skipped {len(skipped)} CV(s) already scanned before.")
            if saved:
                dlg.log(f"\n✅ Saved {len(saved)} CV(s) to the database.")
                dlg.log(f"📂 Scanned CVs moved to:\n{done_dir}")
            if late:
                dlg.log(f"⚠ {len(late)} CV(s) belong to people already in the pool "
                        "— you'll be asked how to handle them next.")
            if res["stopped_at"]:
                dlg.set_final_status(
                    f"Stopped on error — processed {handled}/{total}, {remaining} left.")
                dlg.log(f"\n⛔ Stopped at: {res['stopped_at']}")
                dlg.log("👉 Wait a moment, then click 'Scan CVs with AI' "
                        "to continue with the remaining CVs.")
            elif res["cancelled"]:
                dlg.set_final_status(
                    f"Cancelled — processed {handled}/{total}, {remaining} left.")
                dlg.log("\n✋ Cancelled. Saved CVs were moved to the '…_scanned' folder.")
                if remaining:
                    dlg.log("👉 Click 'Scan CVs with AI' to continue with the rest.")
            elif not handled:
                dlg.set_final_status("No CVs were processed.")
            else:
                dlg.set_final_status(f"Done — {handled}/{total} CVs processed.")
            if late:
                self._handle_late(late)

        subtitle = f"Scanning {total} CVs with {job['model']} · position JD: {job['pos_title']}"
        dlg = ProgressDialog(self._page, "Scanning CVs with AI…", total=total,
                             subtitle=subtitle)
        dlg.start(run, on_finish)

    # ------------------------------------ chặng 3: trùng chỉ thấy sau khi AI đọc
    def _handle_late(self, late):
        """Hỏi về các CV AI đọc ra là người đã có, dùng lại kết quả AI sẵn có.

        Không ghi gì cho tới khi HR chọn. File chỉ chuyển sang '…_scanned' sau
        khi đã lưu hoặc xuất Excel; Skip/Cancel thì file ở lại thư mục gốc.
        """
        job = self._job
        answers = PoolMatchDialog(
            self._page, f"Already in the pool · {len(late)}",
            "The AI read these CVs as people already in the talent pool (scanned-"
            "image CV, or contact details the first check couldn't read). Nothing "
            "has been saved for them yet.",
            self._pool_entries(late, allow_export=True),
            f"Screen & add to {job['pos_title']}",
            hint="Screen & add attaches the CV as a new version of that person and "
                 "keeps their earlier applications and scores. Skip or Cancel leaves "
                 "the files in the original folder.").run()
        if answers is None:
            self.info("Not saved",
                      "These CVs weren't saved — they're still in the original "
                      "folder. Scan again to be asked again.")
            return

        to_save, to_export = [], []
        for (plan, data, _m), (action, cid) in zip(late, answers):
            if action in (pool_dialog.SCREEN, pool_dialog.SEPARATE):
                to_save.append((plan, data, cid if action == pool_dialog.SCREEN else None))
            elif action == pool_dialog.EXPORT:
                to_export.append((plan, data))

        lines, failed = [], []
        if to_save:
            saved = self._save_late(to_save, failed)
            if saved:
                lines.append(f"Saved {saved} CV(s) to the database.")
        if to_export:
            exported = self._export_late(to_export, failed)
            if exported:
                lines.append(f"Exported {exported} CV(s) to Excel (not saved to the database).")
        if failed:
            self.error("Some CVs weren't handled",
                       "\n".join(lines + ["", "Not done (files stay in the original "
                                              "folder):"] + [f"• {f}" for f in failed]))
        elif lines:
            self.info("Done", "\n".join(lines))

    def _save_late(self, items, failed):
        """Lưu các CV trùng muộn HR đã chọn lưu; trả về số CV đã lưu."""
        job = self._job
        saved = 0
        try:
            with shared_db.session("a CV scan"):
                for plan, data, cid in items:
                    p = plan["path"]
                    # Tính lại đích: tên dự kiến lúc quét có thể đã bị file khác chiếm.
                    target = resolve_done_target(p, job["done_dir"])
                    data["cv_path"] = str(target)
                    try:
                        cv_screening.save_scan_result(
                            data, job["position_id"], job["model"], job["extra"],
                            job["jd_hash"], candidate_id=cid)
                    except Exception as exc:   # noqa: BLE001 — gom lỗi báo một lần
                        failed.append(f"{p.name} — {exc}")
                        continue
                    saved += 1
                    try:
                        move_to_done(p, job["done_dir"], target=target)
                    except Exception as exc:   # noqa: BLE001 — đã lưu, chỉ báo
                        failed.append(f"{p.name} — saved, but couldn't move the file: {exc}")
        except repo.WriteBlockedError as exc:
            failed.extend(f"{plan['path'].name} — {exc}" for plan, _d, _c in items[saved:])
        return saved

    def _export_late(self, items, failed):
        """Xuất các CV HR chọn "Export to Excel only"; trả về số CV đã xuất."""
        path, _ = QFileDialog.getSaveFileName(
            self._page, "Save these candidates to Excel",
            "Duplicate_candidates.xlsx", "Excel (*.xlsx)")
        if not path:
            failed.extend(f"{plan['name']} — export cancelled" for plan, _d in items)
            return 0
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            append_rows_to_excel([flatten_result(d) for _p, d in items], path)
        except Exception as exc:   # noqa: BLE001
            failed.extend(f"{plan['name']} — Excel export error: {exc}" for plan, _d in items)
            return 0
        for plan, _d in items:
            try:
                move_to_done(plan["path"], self._job["done_dir"])
            except Exception as exc:   # noqa: BLE001 — đã xuất, chỉ báo
                failed.append(f"{plan['name']} — exported, but couldn't move the file: {exc}")
        return len(items)


def _ai_summary(data):
    """'Nguyễn Văn A · a@b.com · 0912… · score 78' — tóm tắt kết quả AI cho bảng cảnh báo."""
    flat = flatten_result(data)
    bits = [str(flat.get(k) or "").strip() for k in ("name", "email", "phone")]
    score = str(flat.get("fit_score") or "").strip()
    if score:
        bits.append(f"score {score}")
    return " · ".join(b for b in bits if b)
