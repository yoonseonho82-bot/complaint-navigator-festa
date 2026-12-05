"""배포 파일 만들기: 데이터 점검 → 화면 원본(src/app.html)에 데이터 넣기 → 배포 폴더에 HTML 1개 생성.

사용법:  python 도구/빌드.py
- 데이터에 오류가 있으면 배포 파일을 만들지 않고 멈춘다.
- 검수용 엑셀도 함께 다시 만든다.
"""
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src" / "app.html"
DATA = ROOT / "navigator_data.json"
OUT_DIR = ROOT / "배포"
OUT = OUT_DIR / "특이민원 현장대응 내비게이터.html"
# GitHub Pages(main 브랜치 /docs 폴더)로 여는 같은 파일. 웹 주소에 한글 파일명이 들어가지 않게 index.html로 둔다.
PAGES = ROOT / "docs" / "index.html"
MARK = "/*__DATA__*/"
MAX_BYTES = 500 * 1024


def check(d):
    errors, warnings = [], []
    m = d.get("meta", {})
    roles = {r["id"] for r in m.get("roles", [])}
    laws = {l["id"] for l in d.get("laws", [])}
    sits = {s["id"] for s in d.get("situations", [])}
    tpls = {t["id"] for t in d.get("templates", [])}
    for key in ("title", "publisher", "version", "updated", "laws_verified", "disclaimer", "privacy",
                "urgent_notice", "script_hint", "law_notice"):
        if not m.get(key):
            errors.append(f"meta.{key} 비어 있음")
    used = set()
    for s in d["situations"]:
        sid = s["id"]
        if not s.get("ref"):
            errors.append(f"{sid}: 근거(ref) 없음")
        stages = [x["stage"] for x in s["steps"]]
        if stages != sorted(stages):
            errors.append(f"{sid}: 단계 순서 {stages}")
        for x in s["steps"]:
            if x["role"] not in roles:
                errors.append(f"{sid}: 없는 역할 {x['role']}")
            for sc in x.get("scripts", []):
                # 메신저 긴급 문구는 지침 원문이 없어 근거를 표시하지 않는다(결정기록 D-30)
                if not sc.get("ref") and not sc.get("messenger"):
                    errors.append(f"{sid}: 멘트 '{sc.get('label')}' 근거 없음")
        for k in s.get("after", {}):
            if k not in roles:
                errors.append(f"{sid}: 사후조치에 없는 역할 {k}")
        for l in s.get("laws", []):
            used.add(l)
            if l not in laws:
                errors.append(f"{sid}: 없는 법조 {l}")
        for n in s.get("next", []):
            if n["id"] not in sits:
                errors.append(f"{sid}: 없는 연계 상황 {n['id']}")
    for l in laws - used:
        warnings.append(f"어느 상황에도 연결되지 않은 법조: {l}")
    if "N1" not in tpls:
        errors.append("반복민원 결과 화면이 쓰는 서식 N1 없음")
    for p in d.get("principles", []):
        if not p.get("ref"):
            errors.append(f"공통원칙 근거 없음: {p['text'][:20]}")
    # 2.0: 응대 기본·질의응답·유형
    type_ids = {t["id"] for t in d.get("types", [])}
    for s in d["situations"]:
        for t in s.get("types", []):
            if t not in type_ids:
                errors.append(f"{s['id']}: 없는 유형 {t}")
        if not s.get("types"):
            errors.append(f"{s['id']}: 유형 연결 없음")
    for f in d.get("faq", []):
        if not f.get("ref"):
            errors.append(f"질의응답 {f['id']}: 근거 없음")
        for sid in f.get("situations", []):
            if sid not in sits:
                errors.append(f"질의응답 {f['id']}: 없는 상황 {sid}")
    b = d.get("basics", {})
    for sec in b.get("sections", []):
        for x in sec["items"]:
            if not x.get("ref"):
                errors.append(f"응대 기본 '{sec['title']}': 근거 없는 항목")
    for key in ("expressions", "disability"):
        if b and not b.get(key, {}).get("ref"):
            errors.append(f"응대 기본 {key}: 근거 없음")
    # 2.0: 마음 돌봄 — 자가진단 점수 구간이 0점부터 만점까지 빈틈없이 이어지는지
    c = d.get("care")
    if c:
        for k in c["checks"]:
            top = (len(k["options"]) - 1) * len(k["items"])
            if k.get("max") != top:
                errors.append(f"마음 돌봄 {k['id']}: 만점 {k.get('max')} ≠ 계산값 {top}")
            nxt = 0
            for b in k["bands"]:
                if b["min"] != nxt:
                    errors.append(f"마음 돌봄 {k['id']}: 점수 구간 끊김({nxt}점)")
                nxt = b["max"] + 1
            if nxt - 1 != top:
                errors.append(f"마음 돌봄 {k['id']}: 마지막 구간이 만점({top})과 다름")
            if not k.get("ref"):
                errors.append(f"마음 돌봄 {k['id']}: 근거 없음")
        for g in (c["requests"], c["managers"]):
            for x in g["items"]:
                if not x.get("ref"):
                    errors.append(f"마음 돌봄 '{g['title']}': 근거 없는 항목")
    # 대응 기록·통화 타이머·모의훈련
    for key in ("record", "drill"):
        if not m.get(key):
            errors.append(f"meta.{key} 비어 있음")
    for s in d["situations"]:
        if not s.get("link") and not s.get("report_type"):
            errors.append(f"{s['id']}: 보고서 문안용 유형(report_type) 없음")
        t = s.get("timer")
        if t:
            labels = [sc["label"] for x in s["steps"] for sc in x.get("scripts", [])]
            for lb in t["warn_labels"] + t["end_labels"]:
                if not any(l.startswith(lb) for l in labels):
                    errors.append(f"{s['id']}: 타이머가 강조할 멘트 '{lb}' 없음")
            if t["default"] not in t["options"] or min(t["options"]) <= t["warn_before"]:
                errors.append(f"{s['id']}: 타이머 권장시간 값 오류")
    if not m.get("contact", {}).get("phone"):
        errors.append("오류 신고·개선 의견 전화번호(meta.contact.phone) 비어 있음")
    for path, text in strings(d):
        hit = INTERNAL.search(text)
        if hit:
            errors.append(f"화면에 내부용 표현 '{hit.group()}': {path}")
    return errors, warnings


# 받은 파일이 그대로 배포본이어야 하므로 화면 문구에 아래 표현이 있으면 빌드를 멈춘다.
INTERNAL = re.compile(r"검토본|초안|교육용|시안|TODO|TBD|미정|입력 예정|기재 예정|작성 중|임시")


def strings(o, path="DATA"):
    if isinstance(o, dict):
        for k, v in o.items():
            yield from strings(v, f"{path}.{k}")
    elif isinstance(o, list):
        for i, v in enumerate(o):
            yield from strings(v, f"{path}[{i}]")
    elif isinstance(o, str):
        yield path, o


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    d = json.loads(DATA.read_text(encoding="utf-8"))
    errors, warnings = check(d)
    for w in warnings:
        print("주의:", w)
    if errors:
        for e in errors:
            print("오류:", e)
        print("오류가 있어 배포 파일을 만들지 않았습니다.")
        sys.exit(1)

    src = SRC.read_text(encoding="utf-8")
    if src.count(MARK) != 1:
        sys.exit("화면 원본에서 데이터 넣을 자리를 찾지 못했습니다.")
    payload = json.dumps(d, ensure_ascii=False, separators=(",", ":"))
    payload = payload.replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    html = src.replace(MARK, payload).replace(FONT_MARK, font_css(src + DATA.read_text(encoding="utf-8")))
    OUT_DIR.mkdir(exist_ok=True)
    OUT.write_text(html, encoding="utf-8")
    size = OUT.stat().st_size
    print(f"배포 파일: {OUT.relative_to(ROOT)} ({size / 1024:.0f}KB)")
    if size > MAX_BYTES:
        print(f"주의: 파일 크기가 기준({MAX_BYTES // 1024}KB)을 넘었습니다.")
    PAGES.parent.mkdir(exist_ok=True)
    PAGES.write_text(html, encoding="utf-8")
    print(f"웹 배포 파일: {PAGES.relative_to(ROOT)}")

    build_guide(d)
    subprocess.run([sys.executable, str(ROOT / "도구" / "검수엑셀_생성.py")], check=True)


FONT_MARK = "/*__FONT__*/"
FONT_DIR = ROOT / "도구" / "글꼴"
FONT_NAME = "NaviGov Sans"


def font_css(text):
    """Pretendard GOV에서 화면에 쓰인 글자만 골라 HTML 안에 넣는다(인터넷 없는 PC에서도 같은 글꼴).
    Pretendard는 OFL '예약 글꼴 이름'이라 글자를 골라 담은 변형본은 다른 이름(NaviGov Sans)으로 바꾼다."""
    try:
        from fontTools import subset
        from fontTools.ttLib import TTFont
    except ImportError:
        print("주의: fontTools가 없어 글꼴을 넣지 않았습니다(pip install fonttools brotli). 맑은 고딕으로 표시됩니다.")
        return ""
    import base64
    import io
    chars = {c for c in text if ord(c) > 126} | {chr(i) for i in range(32, 127)} | set("○●·…‘’“”→←↓※①②③④⑤ⓘ")
    css = ["/* 글꼴: Pretendard GOV(© Kil Hyung-jin, SIL OFL 1.1, 도구/글꼴/LICENSE.txt)에서 화면에 쓰인 글자만 담아 이름을 바꿈 */"]
    for name, weight in (("Regular", 400), ("Bold", 700)):
        font = TTFont(FONT_DIR / f"PretendardGOV-{name}.woff2")
        opts = subset.Options()
        opts.flavor = "woff2"
        opts.name_IDs = ["*"]
        opts.layout_features = ["kern", "liga", "calt", "ccmp", "locl"]
        sub = subset.Subsetter(opts)
        sub.populate(text="".join(chars))
        sub.subset(font)
        for r in font["name"].names:
            if r.nameID in (1, 3, 4, 6, 16, 17, 21, 22):
                s = r.toUnicode()
                r.string = s.replace("Pretendard GOV", FONT_NAME).replace("PretendardGOV", FONT_NAME.replace(" ", "")).replace("Pretendard", FONT_NAME)
        buf = io.BytesIO()
        font.flavor = "woff2"
        font.save(buf)
        b64 = base64.b64encode(buf.getvalue()).decode()
        css.append(f"@font-face{{font-family:'{FONT_NAME}';font-weight:{weight};font-style:normal;font-display:block;"
                   f"src:url(data:font/woff2;base64,{b64}) format('woff2')}}")
    print(f"글꼴: {FONT_NAME} {len(chars)}자 포함")
    return "\n".join(css)


GUIDE_SRC = ROOT / "src" / "사용안내.html"
GUIDE_PDF = OUT_DIR / "특이민원 현장대응 내비게이터_사용안내.pdf"
BROWSERS = [
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
]


def build_guide(d):
    """사용 안내(공문 붙임용 A4 1쪽)를 데이터의 버전·연락처로 채워 PDF로 만든다."""
    m = d["meta"]
    values = {
        "title": m["title"], "publisher": m["publisher"], "version": m["version"], "updated": m["updated"],
        "laws": m["laws_verified"][:10], "phone": m["contact"]["phone"], "file": OUT.name,
        "sits": str(len(d["situations"])),
    }
    html = GUIDE_SRC.read_text(encoding="utf-8")
    for k, v in values.items():
        html = html.replace("{{" + k + "}}", v)
    if "{{" in html:
        sys.exit("사용 안내에 채우지 못한 항목이 있습니다.")
    tmp = OUT_DIR / "_사용안내.html"
    tmp.write_text(html, encoding="utf-8")
    browser = next((b for b in BROWSERS if b.exists()), None)
    if not browser:
        print("주의: Edge·Chrome을 찾지 못해 사용 안내 PDF를 만들지 못했습니다.")
        tmp.unlink()
        return
    subprocess.run([str(browser), "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={GUIDE_PDF}", tmp.as_uri()],
                   check=True, capture_output=True, timeout=60)
    tmp.unlink()
    print(f"사용 안내: {GUIDE_PDF.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
