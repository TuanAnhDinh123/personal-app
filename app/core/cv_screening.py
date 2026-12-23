"""Đọc JD · kiểm tra trùng pool · lưu kết quả AI chấm CV.

Dùng chung cho hai nơi gọi AI chấm CV theo JD của một vị trí:
    • AI CV Scan (app_qt/tools/ai_scan_cv.py) — quét cả thư mục PDF;
    • Candidate Manager → "Screen for another position" — chấm lại người đã có
      trong pool bằng file CV mới nhất của họ.

Không phụ thuộc Qt. Việc gọi Gemini nằm ở `app.core.ai_cv_scan._call_gemini`.

Ba cách lưu một lượt chấm:
    save_scan_result   CV mới → tạo ứng viên mới, hoặc thêm BẢN CV MỚI cho
                       người đã có (hồ sơ cập nhật theo bản mới).
    save_screening     DÙNG LẠI bản CV đã có (cùng file, hoặc chấm từ pool):
                       không thêm candidate_cvs, không đụng hồ sơ — chỉ thêm
                       đơn (nếu chưa có đơn mở) và một lượt chấm.
"""
import os
import re
from datetime import date
from pathlib import Path

from app.core import cv_repository as repo
from app.core import cv_schema

# Dấu "hồ sơ vào app bằng đường quét tự động" — không phải sàn cung cấp CV
# (xem cv_schema.CANDIDATE_SOURCE_AUTO).
SOURCE_AUTO = cv_schema.CANDIDATE_SOURCE_AUTO

ORIGIN_APPLIED = "Applied"
ORIGIN_POOL = "Pool search"
EVAL_SOURCE_SCAN = "CV scan"
EVAL_SOURCE_POOL = "Pool search"

# Pool status cần cảnh báo nổi bật và mặc định KHÔNG screen.
CAUTION_POOL_STATUSES = ("Do Not Contact", "Hired")

# Lý do trùng hiển thị trên bảng cảnh báo.
REASON_SAME_FILE = "Same file"


# ═══════════════════════════════ JD ═════════════════════════════════════

class JdError(Exception):
    """Không lấy được JD của vị trí — `title` + `message` hiện thẳng cho người dùng."""

    def __init__(self, title, message):
        super().__init__(message)
        self.title = title
        self.message = message


def position_label(pos) -> str:
    """Tên vị trí để hiện trên UI ("#12" nếu chưa đặt tên)."""
    return (pos["position_title"] or f"#{pos['position_id']}").strip()


# ═══════════════════════ Danh sách vị trí cho ô chọn ═══════════════════════
# Quy tắc DÙNG CHUNG cho mọi ô chọn vị trí của luồng tuyển dụng (ô lọc và form
# của Candidate Manager, AI CV Scan, Screen for another position). Trang Master
# Data → Positions và Export to Excel vẫn đọc thẳng repo.list_positions() để
# thấy MỌI vị trí.

CLOSED_SUFFIX = " (Closed)"


def is_position_closed(pos) -> bool:
    """Vị trí có status Closed (không phân biệt hoa thường). Open, Paused và
    status trống đều tính là còn dùng."""
    return (pos["status"] or "").strip().casefold() == "closed"


def _distinct_title(pos, twins) -> str:
    """Tên vị trí, thêm mã JRF (không có thì ID) khi có vị trí khác trùng tên."""
    title = position_label(pos)
    if len(twins) < 2:
        return title
    jrf = (pos["jrf_code"] or "").strip()
    same_jrf = sum(1 for t in twins if (t["jrf_code"] or "").strip() == jrf)
    return f"{title} [JRF {jrf}]" if jrf and same_jrf == 1 else \
        f"{title} [ID {pos['position_id']}]"


def position_choices(include_closed=False, keep_ids=(), describe=None, rows=None):
    """[(nhãn, row vị trí)] cho một ô chọn vị trí — mỗi nhãn ứng với đúng một
    position_id.

    - Ẩn vị trí Closed, trừ khi `include_closed` hoặc id nằm trong `keep_ids`
      (vd form sửa ứng viên đang thuộc vị trí đã đóng).
    - Vị trí Closed được hiện thì xếp CUỐI, nhãn có đuôi " (Closed)".
    - Trùng tên (không phân biệt hoa thường/khoảng trắng) → thêm "[JRF …]" hoặc
      "[ID …]". Xét trùng trên TOÀN BỘ vị trí, kể cả vị trí đang ẩn, để nhãn
      không đổi khi bật/tắt hiện vị trí Closed.
    - `describe(row, title)` (tùy chọn) dựng nhãn từ tên đã phân biệt (vd thêm
      tên phòng ban); đuôi " (Closed)" luôn gắn cuối.
    - `rows`: danh sách vị trí có sẵn; bỏ trống thì đọc repo.list_positions()
      (giữ thứ tự theo tên của nó).
    """
    rows = list(repo.list_positions() if rows is None else rows)
    groups = {}
    for r in rows:
        groups.setdefault(" ".join(position_label(r).split()).casefold(), []).append(r)
    keep = {str(i) for i in keep_ids if i not in (None, "")}

    shown, closed = [], []
    for r in rows:
        is_closed = is_position_closed(r)
        if is_closed and not include_closed and str(r["position_id"]) not in keep:
            continue
        title = _distinct_title(
            r, groups[" ".join(position_label(r).split()).casefold()])
        label = describe(r, title) if describe else title
        (closed if is_closed else shown).append(
            (label + CLOSED_SUFFIX if is_closed else label, r))

    # Chốt chặn cuối: nhãn vẫn trùng (vd hai vị trí cùng tên khác phòng ban mà
    # tên một cái lại trùng nhãn đã thêm mã) → gắn thêm ID.
    out, seen = [], set()
    for label, r in shown + closed:
        if label in seen:
            label = f"{label} [ID {r['position_id']}]"
        seen.add(label)
        out.append((label, r))
    return out


def load_position_jd(pos):
    """(nội dung JD, mã băm JD) của một vị trí; lỗi thì ném `JdError`.

    JD lấy từ file đã gắn cho vị trí (`positions.jd_file_path`, mỗi vị trí đúng
    một JD). Mã băm lưu kèm mỗi lượt chấm để biết điểm cũ còn khớp JD hiện hành.
    """
    from app.core.ai_cv_scan import read_jd_file

    title = position_label(pos)
    jd_file = (pos["jd_file_path"] or "").strip()
    if not jd_file:
        raise JdError(
            "Position has no JD",
            f'The position "{title}" has no JD file attached.\n\n'
            "Go to Master Data → Positions, edit this position and choose a JD "
            "file (PDF/DOCX/TXT).")
    if not os.path.isfile(jd_file):
        raise JdError(
            "JD file not found",
            f'The JD file for "{title}" is no longer at the saved path:\n'
            f"{jd_file}\n\nIt may have been moved/renamed — go to Master Data → "
            "Positions to re-select it.")
    try:
        jd = read_jd_file(jd_file)
    except Exception as exc:   # noqa: BLE001 — lỗi đọc file nào cũng báo cùng một kiểu
        raise JdError("Can't read JD",
                      f'Error reading the JD file for "{title}":\n{jd_file}\n\n{exc}')
    if not jd.strip():
        raise JdError("Empty JD",
                      f'The JD file for "{title}" has no text '
                      f"(scanned-image PDF?):\n{jd_file}")
    return jd, repo.text_hash(jd)


# ═══════════════════════ KẾT QUẢ AI → DỮ LIỆU DB ════════════════════════

def read_cv_text(path) -> str:
    """Toàn văn CV — nguồn cho tìm kiếm, so trùng & chấm lại sau này.

    Trích bằng thư viện, KHÔNG tốn lượt gọi AI. Đọc hỏng (PDF ảnh scan, file
    lạ) thì trả về "" — chỉ mất tìm toàn văn/so trùng sớm, không chặn luồng.
    """
    try:
        from app.core.cv_scan import _extract_cv_text
        return _extract_cv_text(Path(path)) or ""
    except Exception:   # noqa: BLE001 — thiếu text không phải lỗi chặn quét
        return ""


def _num(value):
    """Chuỗi số/tiền do AI trả ("20,000,000 VND", "3.5 years") → float, hoặc None."""
    text = re.sub(r"[^\d.]", "", str(value or "").replace(",", ""))
    try:
        return float(text) if text else None
    except ValueError:
        return None


def dedupe_skills(names):
    """Bỏ kỹ năng trùng, giữ cách viết xuất hiện trước ("AutoCAD" + "autocad" → 1).

    Chỉ dọn phần chữ hiển thị; bảng `candidate_skills` còn gộp sâu hơn nữa nhờ
    tra qua danh mục `skills` và các bí danh của nó.
    """
    seen, out = set(), []
    for name in names or []:
        text = " ".join(str(name).split())
        key = text.lower()
        if text and key not in seen:
            seen.add(key)
            out.append(text)
    return out


def candidate_payload(profile, received_at):
    """Phần `profile` của AI → dict cột bảng `candidates`.

    Chỉ chứa dữ liệu TRUNG TÍNH (không dính JD nào). `experience_as_of` gắn
    bằng ngày nhận CV để về sau còn biết con số kinh nghiệm này đúng tại thời
    điểm nào.
    """
    salary_text = str(profile.get("expected_salary") or "").strip()
    available = repo.parse_date(profile.get("available_from"))
    return {
        "full_name":        profile.get("name") or "",
        "email":            profile.get("email") or "",
        "phone":            profile.get("phone") or "",
        "date_of_birth":    profile.get("dob") or "",
        "gender":           profile.get("gender") or "",
        "address":          profile.get("address") or "",
        "city":             profile.get("city") or "",
        "source":           SOURCE_AUTO,
        "current_title":    profile.get("current_title") or "",
        "industry":         profile.get("industry") or "",
        "years_experience": _num(profile.get("years_experience")),
        "experience_as_of": received_at,
        "education":        profile.get("education") or "",
        "major":            profile.get("major") or "",
        "languages":        profile.get("languages") or "",
        "skills_text":      "; ".join(dedupe_skills(profile.get("skills"))),
        "profile_summary":  profile.get("profile_summary") or "",
        "expected_salary":  _num(salary_text),
        # Giữ nguyên chữ AI đọc được ("20tr gross", "thương lượng") — con số
        # bóc ra ở trên có thể mất ngữ cảnh.
        "salary_note":      salary_text,
        "available_from":   available.isoformat() if available else "",
    }


def experience_rows(experiences, received_at):
    """Phần `experiences` của AI → list dict cột bảng `candidate_experiences`."""
    rows = []
    for i, item in enumerate(experiences or []):
        start = repo.parse_date(item.get("start_date"))
        if not start:
            continue          # không có mốc bắt đầu thì không tính được thời gian
        end = repo.parse_date(item.get("end_date"))
        rows.append({
            "company":     item.get("company") or "",
            "job_title":   item.get("job_title") or "",
            "industry":    item.get("industry") or "",
            "start_date":  start.isoformat(),
            "end_date":    end.isoformat() if end else "",
            "as_of_date":  received_at,
            "is_current":  1 if (item.get("is_current") or not end) else 0,
            "description": item.get("description") or "",
            "sort_order":  i,
        })
    return rows


def _insert_evaluation(candidate_id, position_id, application_id, cv_id,
                       evaluation, model, jd_hash, extra, source):
    return repo.insert_evaluation({
        "candidate_id":   candidate_id,
        "position_id":    position_id,
        "application_id": application_id,
        "cv_id":          cv_id,
        "source":         source,
        "ai_score":       evaluation.get("fit_score"),
        "matched_skills": evaluation.get("matched_skills") or "",
        "missing_skills": evaluation.get("missing_skills") or "",
        "summary":        evaluation.get("fit_summary") or "",
        "strengths":      evaluation.get("strengths") or "",
        "weaknesses":     evaluation.get("weaknesses") or "",
        "model":          model,
        "jd_hash":        jd_hash,
        "extra_prompt":   extra,
    })


# ══════════════════════════════ LƯU ═════════════════════════════════════

def save_scan_result(data, position_id, model, extra, jd_hash, candidate_id=None) -> int:
    """Ghi MỘT kết quả quét có file CV MỚI vào DB — trả về candidate_id.

    `candidate_id` có giá trị = thêm BẢN CV MỚI cho người đã có trong pool (hồ
    sơ được cập nhật theo bản mới nhất, bản cũ vẫn giữ nguyên); None = tạo ứng
    viên mới. Đơn ứng tuyển: dùng lại đơn còn mở cùng vị trí nếu đơn đó cùng
    Year với năm hiện tại, ngược lại tạo đơn mới (`repo.ensure_application`
    với `renew_other_year`).

    Một lượt quét chạm 6 bảng: candidates · candidate_cvs · candidate_experiences
    · candidate_skills · applications · candidate_evaluations.
    """
    profile = data.get("profile") or {}
    received_at = date.today().isoformat()
    payload = candidate_payload(profile, received_at)

    if candidate_id:
        # Người đã có: chỉ cập nhật những ô AI đọc được, không xóa dữ liệu cũ
        # bằng chuỗi rỗng (bản CV mới có thể thiếu thông tin bản cũ đã có).
        repo.update_candidate(candidate_id, {k: v for k, v in payload.items() if v})
    else:
        candidate_id = repo.insert_candidate(payload)

    cv_id = repo.add_candidate_cv(candidate_id, {
        "file_path":   data.get("cv_path") or "",
        "file_hash":   data.get("file_hash") or "",
        "received_at": received_at,
        "batch":       data.get("batch"),
        "source":      SOURCE_AUTO,
        "cv_text":     data.get("cv_text") or "",
        "scanned_at":  data.get("scanned_at"),
        "scan_model":  model,
        **{k: v for k, v in payload.items() if k in repo.PROFILE_SNAPSHOT_FIELDS},
    })
    repo.replace_candidate_experiences(
        candidate_id, cv_id, experience_rows(data.get("experiences"), received_at))
    # Chốt lại số năm kinh nghiệm theo dòng thời gian vừa ghi — con số AI tự
    # ước lượng chỉ dùng khi CV không nêu được mốc thời gian nào.
    repo.sync_experience_years(candidate_id, cv_id)
    repo.replace_candidate_skills(candidate_id, cv_id, dedupe_skills(profile.get("skills")))

    application_id = repo.ensure_application(candidate_id, position_id, {
        "cv_id": cv_id, "origin": ORIGIN_APPLIED, "source": SOURCE_AUTO,
        "status": cv_schema.CANDIDATE_STATUS_DEFAULT,
    }, renew_other_year=True)
    _insert_evaluation(candidate_id, position_id, application_id, cv_id,
                       data.get("evaluation") or {}, model, jd_hash, extra,
                       EVAL_SOURCE_SCAN)
    return candidate_id


def save_screening(candidate_id, position_id, cv_id, evaluation, model, jd_hash,
                   extra="", origin=ORIGIN_APPLIED, eval_source=EVAL_SOURCE_SCAN,
                   application_source=None) -> int:
    """Chấm một người ĐÃ CÓ trong pool bằng bản CV đã lưu — trả về application_id.

    Không thêm bản CV, không ghi đè hồ sơ: chỉ thêm đơn cho vị trí (đơn còn mở
    cùng vị trí thì dùng lại) và MỘT lượt chấm. Đơn ở vị trí khác, trạng thái,
    phỏng vấn và điểm cũ giữ nguyên.
    """
    data = {"cv_id": cv_id, "origin": origin,
            "status": cv_schema.CANDIDATE_STATUS_DEFAULT}
    if application_source:
        data["source"] = application_source
    application_id = repo.ensure_application(candidate_id, position_id, data)
    _insert_evaluation(candidate_id, position_id, application_id, cv_id,
                       evaluation or {}, model, jd_hash, extra, eval_source)
    return application_id


def log_pool_screening(candidate_id, application_id, position_title, score) -> None:
    """Một dòng lịch sử (loại Note) cho lượt "Screen for another position"."""
    score_text = "" if score in (None, "") else f" — AI score {score}"
    repo.log_activity({
        "candidate_id":   candidate_id,
        "application_id": application_id,
        "type":           "Note",
        "subject":        f"Screened from the talent pool for {position_title}{score_text}",
    })


# ═════════════════ KIỂM TRA TRÙNG TRƯỚC KHI GỌI AI ══════════════════════

# Kết quả phân loại một file PDF trước khi quét (khóa "kind" của plan):
KIND_NEW = "new"            # không trùng ai → quét như bình thường
KIND_SCANNED = "scanned"    # cùng file, người đó đã được chấm cho vị trí này → bỏ qua
KIND_POOL = "pool"          # trùng người trong pool → hỏi HR (bảng cảnh báo)


def precheck_files(files, position_id, ctx=None) -> dict:
    """Phân loại các PDF so với pool TRƯỚC khi gọi AI. Chỉ đọc DB, không ghi gì.

    Mỗi file: băm nội dung, đọc text tại máy, tìm email/SĐT bằng regex, rồi so
    với pool (SĐT so theo dạng chuẩn hóa). Trả về
        {"plans": [plan…], "cancelled": bool}
    với mỗi plan là dict:
        path, name, digest, text, email, phone, kind (KIND_*),
        matches  — [(Row ứng viên, [lý do…])] khi kind = KIND_POOL,
        same_file_cv — Row candidate_cvs khi file này đã quét rồi (None nếu không).

    `ctx` (tùy chọn) là ngữ cảnh luồng nền của ProgressDialog: status/step/log/
    cancelled. Hủy giữa chừng → cancelled=True, plans dở dang.
    """
    from app.core.cv_scan import _find_email, _find_phone

    index = repo.contact_index()
    plans = []
    total = len(files)
    for i, path in enumerate(files, start=1):
        if ctx is not None:
            if ctx.cancelled:
                return {"plans": plans, "cancelled": True}
            ctx.status(f"Checking the pool ({i}/{total}) {path.name}")
        digest = repo.file_hash(path)
        text = read_cv_text(path)
        plan = {
            "path": path, "name": path.name, "digest": digest, "text": text,
            "email": _find_email(text) if text else "",
            "phone": _find_phone(text) if text else "",
            "kind": KIND_NEW, "matches": [], "same_file_cv": None,
        }
        cv = repo.find_cv_by_hash(digest) if digest else None
        if cv is not None:
            owner = index["rows"].get(cv["candidate_id"])
            if owner is None or repo.has_evaluation(cv["candidate_id"], position_id):
                # Đã chấm cho đúng vị trí này (hoặc bản CV mồ côi) → bỏ qua.
                plan["kind"] = KIND_SCANNED
            else:
                reasons = [REASON_SAME_FILE]
                for row, why in repo.match_contacts(plan["email"], plan["phone"], index):
                    if row["candidate_id"] == owner["candidate_id"]:
                        reasons += why
                plan.update(kind=KIND_POOL, same_file_cv=cv,
                            matches=[(owner, reasons)])
        else:
            matches = repo.match_contacts(plan["email"], plan["phone"], index)
            if matches:
                plan.update(kind=KIND_POOL, matches=matches)
        plans.append(plan)
        if ctx is not None:
            ctx.step()
    return {"plans": plans, "cancelled": False}


# ══════════════ "SCREEN FOR ANOTHER POSITION" (từ Candidate Manager) ════════

class CvFileError(Exception):
    """Người này không có file CV PDF dùng được — message hiện cho người dùng."""


def latest_cv_pdf(candidate_id):
    """(cv_id, đường dẫn PDF) của bản CV mới nhất; không dùng được thì ném CvFileError."""
    cand = repo.get_candidate(candidate_id)
    cv_id = cand["latest_cv_id"] if cand is not None else None
    cv = repo.get_candidate_cv(cv_id) if cv_id else None
    path = (cv["file_path"] or "").strip() if cv is not None else ""
    if not path:
        raise CvFileError("no CV file on record")
    if not os.path.isfile(path):
        raise CvFileError(f"CV file not found: {path}")
    if Path(path).suffix.lower() != ".pdf":
        raise CvFileError(f"CV file is not a PDF: {os.path.basename(path)}")
    return cv_id, path
