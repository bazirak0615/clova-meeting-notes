"""회의록 정리 도구 — 로컬 웹앱 (단일 사용자, localhost 전용).

역할 분담:
- AI 요약/구조화: Claude Code (raw.txt → minutes.md 작성)
- 이 웹앱: 회의록 보관·목록·검색·미리보기·Word/PDF 다운로드 + 변환 트리거
"""
import json
import re
import shutil
import sys
from datetime import date
from pathlib import Path

import markdown as md_lib
from flask import (
    Flask,
    abort,
    redirect,
    render_template,
    request,
    send_from_directory,
    url_for,
)

# 포터블(embeddable) Python은 스크립트 폴더를 자동으로 sys.path에 넣지 않으므로 직접 추가
sys.path.insert(0, str(Path(__file__).resolve().parent))
import convert

BASE_DIR = Path(__file__).parent
MINUTES_DIR = BASE_DIR / "minutes"
RAW_DIR = BASE_DIR / "raw"
TEMPLATE_PATH = BASE_DIR / "minutes_template.md"
MINUTES_DIR.mkdir(exist_ok=True)
RAW_DIR.mkdir(exist_ok=True)

app = Flask(__name__)

_ILLEGAL = re.compile(r'[\\/:*?"<>|]')


def safe_name(text):
    """폴더명에 못 쓰는 문자 제거."""
    return _ILLEGAL.sub("", text).strip().replace(" ", "_")[:80] or "회의록"


def unique_folder(name, exclude=None):
    """중복 폴더명이면 _2, _3… suffix 부여 (exclude는 충돌서 제외할 자기 자신 폴더명)."""
    if not (MINUTES_DIR / name).exists() or name == exclude:
        return name
    i = 2
    while (MINUTES_DIR / f"{name}_{i}").exists():
        i += 1
    return f"{name}_{i}"


def parse_participants(form):
    """폼에서 참석자(이름/조직/직함) 행 파싱 — 한 항목이라도 채워진 행만."""
    names = form.getlist("p_name")
    orgs = form.getlist("p_org")
    roles = form.getlist("p_title")
    out = []
    for n, o, r in zip(names, orgs, roles):
        if n.strip() or o.strip() or r.strip():
            out.append({"name": n.strip(), "org": o.strip(), "title": r.strip()})
    return out


def parse_minutes(md_text):
    """minutes.md에서 제목·핵심요약을 추출."""
    title = ""
    summary = []
    section = None
    for line in md_text.splitlines():
        s = line.strip()
        if s.startswith("# ") and not title:
            title = s[2:].strip()
        elif s.startswith("## "):
            section = s[3:].strip()
        elif section and "핵심 결과 요약" in section and (s.startswith("- ") or s.startswith("* ")):
            item = s[2:].strip()
            if item and not item.startswith("("):
                summary.append(item)
    return title, summary[:3]


def list_minutes():
    """minutes/ 폴더 스캔 → 회의록 메타 목록 (최신순)."""
    items = []
    for folder in MINUTES_DIR.iterdir():
        if not folder.is_dir():
            continue
        md_path = folder / "minutes.md"
        raw_path = folder / "raw.txt"
        meta_path = folder / "meta.json"
        meta = {}
        if meta_path.exists():
            try:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
            except Exception:  # noqa: BLE001
                meta = {}
        title, summary = "", []
        if md_path.exists():
            title, summary = parse_minutes(md_path.read_text(encoding="utf-8"))
        ts, te = meta.get("time_start", ""), meta.get("time_end", "")
        time_str = f"{ts}~{te}" if ts and te else (ts or te or "")
        items.append(
            {
                "folder": folder.name,
                "title": title or meta.get("title") or folder.name,
                "date": meta.get("date", folder.name[:10]),
                "time": time_str,
                "summary": summary,
                "participants": meta.get("participants", []),
                "has_minutes": md_path.exists(),
                "has_raw": raw_path.exists(),
                "has_docx": (folder / "minutes.docx").exists(),
                "has_pdf": (folder / "minutes.pdf").exists(),
            }
        )
    items.sort(key=lambda x: (x["date"], x["folder"]), reverse=True)
    return items


@app.route("/")
def index():
    q = request.args.get("q", "").strip()
    ym = request.args.get("ym", "").strip()  # YYYY-MM 필터
    all_items = list_minutes()

    # 연-월 아카이브 집계 (전체 기준, 내림차순) → {연도: [(YYYY-MM, 건수), ...]}
    month_counts = {}
    for it in all_items:
        key = it["date"][:7]
        if len(key) == 7:
            month_counts[key] = month_counts.get(key, 0) + 1
    years = {}
    for ymk in sorted(month_counts, reverse=True):
        years.setdefault(ymk[:4], []).append((ymk, month_counts[ymk]))

    items = all_items
    if ym:
        items = [it for it in items if it["date"].startswith(ym)]
    if q:
        ql = q.lower()
        filtered = []
        for it in items:
            md_path = MINUTES_DIR / it["folder"] / "minutes.md"
            text = md_path.read_text(encoding="utf-8") if md_path.exists() else ""
            ptext = " ".join(
                f"{p.get('name', '')} {p.get('org', '')} {p.get('title', '')}"
                for p in it["participants"]
            )
            if ql in (it["title"] + text + ptext).lower():
                filtered.append(it)
        items = filtered

    # 날짜별 그룹핑 (items는 이미 날짜 역순 정렬됨)
    grouped = []
    for it in items:
        if grouped and grouped[-1][0] == it["date"]:
            grouped[-1][1].append(it)
        else:
            grouped.append((it["date"], [it]))

    return render_template(
        "index.html",
        grouped=grouped,
        q=q,
        ym=ym,
        years=years,
        total=len(items),
        total_all=len(all_items),
    )


def load_meta(folder_path):
    meta_path = folder_path / "meta.json"
    if meta_path.exists():
        try:
            return json.loads(meta_path.read_text(encoding="utf-8"))
        except Exception:  # noqa: BLE001
            return {}
    return {}


@app.route("/minutes/<folder>")
def detail(folder):
    folder_path = MINUTES_DIR / folder
    if not folder_path.is_dir():
        abort(404)
    md_path = folder_path / "minutes.md"
    raw_path = folder_path / "raw.txt"
    html = None
    md_source = ""
    if md_path.exists():
        md_source = md_path.read_text(encoding="utf-8")
        html = md_lib.markdown(
            md_source, extensions=["tables", "nl2br", "sane_lists"]
        )
    raw_text = raw_path.read_text(encoding="utf-8") if raw_path.exists() else ""
    template_text = (
        TEMPLATE_PATH.read_text(encoding="utf-8") if TEMPLATE_PATH.exists() else ""
    )
    return render_template(
        "detail.html",
        folder=folder,
        html=html,
        md_source=md_source,
        raw_text=raw_text,
        template_text=template_text,
        meta=load_meta(folder_path),
        has_docx=(folder_path / "minutes.docx").exists(),
        has_pdf=(folder_path / "minutes.pdf").exists(),
    )


@app.route("/new", methods=["GET", "POST"])
def new():
    if request.method == "POST":
        title = request.form.get("title", "").strip() or "회의록"
        mdate = request.form.get("date", "").strip() or date.today().isoformat()
        time_start = request.form.get("time_start", "").strip()
        time_end = request.form.get("time_end", "").strip()
        raw_text = request.form.get("raw_text", "").strip()
        participants = parse_participants(request.form)

        # 중복 폴더명 가드 (덮어쓰기 방지 → _2, _3 …)
        folder_name = unique_folder(f"{mdate}_{safe_name(title)}")
        folder_path = MINUTES_DIR / folder_name
        folder_path.mkdir(parents=True, exist_ok=True)
        (folder_path / "raw.txt").write_text(raw_text, encoding="utf-8")
        (folder_path / "meta.json").write_text(
            json.dumps(
                {
                    "title": title,
                    "date": mdate,
                    "time_start": time_start,
                    "time_end": time_end,
                    "participants": participants,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
        return redirect(url_for("detail", folder=folder_name))
    return render_template("new.html", today=date.today().isoformat())


@app.route("/minutes/<folder>/regenerate", methods=["POST"])
def regenerate(folder):
    """minutes.md → docx/pdf 재생성 (md를 수정한 뒤 클릭)."""
    md_path = MINUTES_DIR / folder / "minutes.md"
    if not md_path.exists():
        abort(404)
    convert.convert_minutes(md_path)
    return redirect(url_for("detail", folder=folder))


@app.route("/minutes/<folder>/save", methods=["POST"])
def save_minutes(folder):
    """Claude Desktop이 정리한 마크다운을 붙여넣어 저장 + Word/PDF 변환."""
    folder_path = MINUTES_DIR / folder
    if not folder_path.is_dir():
        abort(404)
    md_text = request.form.get("minutes_md", "").strip()
    if md_text:
        md_path = folder_path / "minutes.md"
        md_path.write_text(md_text, encoding="utf-8")
        try:
            convert.convert_minutes(md_path)
        except Exception as exc:  # noqa: BLE001
            print(f"[경고] 변환 실패(Word 확인): {exc}")
    return redirect(url_for("detail", folder=folder))


@app.route("/minutes/<folder>/download/<fmt>")
def download(folder, fmt):
    folder_path = MINUTES_DIR / folder
    fname = {"docx": "minutes.docx", "pdf": "minutes.pdf", "md": "minutes.md"}.get(fmt)
    if not fname or not (folder_path / fname).exists():
        abort(404)
    # 다운로드 파일명을 회의명 기준으로
    download_name = f"{folder}.{fmt}"
    return send_from_directory(
        folder_path, fname, as_attachment=True, download_name=download_name
    )


@app.route("/minutes/<folder>/edit", methods=["GET", "POST"])
def edit(folder):
    """회의록 정보(회의명·날짜·시간·참석자) 수정. 회의명·날짜 변경 시 폴더도 이동."""
    folder_path = MINUTES_DIR / folder
    if not folder_path.is_dir():
        abort(404)
    meta = load_meta(folder_path)
    if request.method == "POST":
        title = request.form.get("title", "").strip() or meta.get("title") or "회의록"
        mdate = (
            request.form.get("date", "").strip()
            or meta.get("date")
            or date.today().isoformat()
        )
        new_meta = {
            "title": title,
            "date": mdate,
            "time_start": request.form.get("time_start", "").strip(),
            "time_end": request.form.get("time_end", "").strip(),
            "participants": parse_participants(request.form),
        }
        # 회의명·날짜가 바뀌면 폴더명도 갱신 (폴더 통째 이동, 내부 파일 유지)
        desired = f"{mdate}_{safe_name(title)}"
        if desired != folder:
            new_name = unique_folder(desired, exclude=folder)
            new_path = MINUTES_DIR / new_name
            folder_path.rename(new_path)
            folder_path, folder = new_path, new_name
        (folder_path / "meta.json").write_text(
            json.dumps(new_meta, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        return redirect(url_for("detail", folder=folder))
    return render_template("edit.html", folder=folder, meta=meta)


@app.route("/minutes/<folder>/delete", methods=["POST"])
def delete(folder):
    """회의록 폴더 통째 삭제."""
    folder_path = MINUTES_DIR / folder
    if folder_path.is_dir():
        shutil.rmtree(folder_path)
    return redirect(url_for("index"))


if __name__ == "__main__":
    import threading
    import webbrowser

    # 서버 기동 직후 브라우저 자동 오픈
    threading.Timer(1.2, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    # localhost 전용 바인딩 (외부 네트워크 노출 차단)
    app.run(host="127.0.0.1", port=5000, debug=False)
