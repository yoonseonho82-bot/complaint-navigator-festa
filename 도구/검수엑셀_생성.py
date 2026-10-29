"""navigator_data.json → 검수용 엑셀 생성.

사용법:  python 도구/검수엑셀_생성.py
데이터(JSON)를 고친 뒤 실행하면 검수용 엑셀이 다시 만들어진다.
엑셀은 사람이 읽고 의견을 적는 용도이며, 프로그램은 JSON만 사용한다.
"""
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "navigator_data.json"
OUT = ROOT / "특이민원 내비게이터_내용데이터(검수용).xlsx"

HEAD_FILL = PatternFill("solid", fgColor="1F4E8C")
NOTE_FILL = PatternFill("solid", fgColor="FFF4CC")
THIN = Side(style="thin", color="C8CDD5")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUMS = "①②③④⑤⑥⑦⑧⑨⑩"


def numbered(items):
    return "\n".join(f"{NUMS[i] if i < len(NUMS) else '·'} {t}" for i, t in enumerate(items))


def sheet(wb, title, headers, widths, rows, review=True):
    ws = wb.create_sheet(title)
    if review:
        headers = headers + ["검수의견"]
        widths = widths + [30]
    ws.append(headers)
    for r in rows:
        ws.append(list(r) + ([""] if review else []))
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDER
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    if review:
        for row in ws.iter_rows(min_row=2, min_col=len(headers), max_col=len(headers)):
            for c in row:
                c.fill = NOTE_FILL
    ws.freeze_panes = "A2"
    return ws


def main():
    d = json.loads(SRC.read_text(encoding="utf-8"))
    m = d["meta"]
    role = {r["id"]: r["name"] for r in m["roles"]}
    law = {l["id"]: l for l in d["laws"]}
    sit = {s["id"]: s for s in d["situations"]}

    wb = Workbook()
    ws = wb.active
    ws.title = "0.안내"
    info = [
        ("제목", m["title"]), ("발행", m["publisher"]), ("버전", m["version"]), ("갱신일", m["updated"]),
        ("법령 확인", m["laws_verified"]), ("출처", "\n".join(m["sources"])), ("면책 문구", m["disclaimer"]),
        ("개인정보", m["privacy"]), ("이 도구가 하는 일", "\n".join(m["scope"]["does"])),
        ("하지 않는 일", "\n".join(m["scope"]["not"])),
        ("역할", "\n".join(f"{r['name']}: {r['desc']}" for r in m["roles"])),
        ("검수 방법", "각 시트의 노란 '검수의견' 칸에 의견을 적어 주십시오. 이 엑셀은 navigator_data.json에서 자동 생성되므로 내용 수정은 JSON에 반영됩니다."),
    ]
    for k, v in info:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 100
    for row in ws.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = BORDER
        row[0].font = Font(bold=True)

    sheet(wb, "1.공통원칙", ["번호", "원칙", "근거"], [6, 90, 30],
          [(i + 1, p["text"], p["ref"]) for i, p in enumerate(d["principles"])])

    rows = []
    for s in d["situations"]:
        for st in s["steps"]:
            scripts = st.get("scripts", [])
            rows.append((
                s["id"], s["channel"], s["name"], s["type"], st["stage"], st["title"], role[st["role"]],
                numbered(st["actions"]),
                "\n\n".join(f"[{x['label']}] {x['text']}" for x in scripts),
                "\n".join(x.get("ref") or "(메신저 문구: 근거 표시 없음)" for x in scripts),
                s["ref"],
                s.get("note", ""),
            ))
    sheet(wb, "2.상황별 대응", ["ID", "채널", "상황", "지침 유형", "단계", "단계명", "역할", "조치", "안내 멘트", "멘트 근거", "상황 근거", "비고"],
          [6, 9, 18, 10, 6, 18, 8, 50, 50, 22, 26, 24], rows)

    rows = []
    for s in d["situations"]:
        for rid, items in s["after"].items():
            if items:
                rows.append((s["id"], s["name"], role[rid], numbered(items)))
    sheet(wb, "3.사후조치", ["ID", "상황", "역할", "사후 조치"], [6, 22, 8, 70], rows)

    rows = []
    for s in d["situations"]:
        rows.append((s["id"], s["name"], ", ".join(f"{law[x]['name']}" for x in s["laws"]),
                     "\n".join(f"{n['when']} → {n['id']} {sit[n['id']]['name']}" for n in s.get("next", []))))
    sheet(wb, "4.적용법조·연계", ["ID", "상황", "관련 법조", "상황이 바뀌면(연계 화면)"], [6, 22, 50, 50], rows)

    sheet(wb, "5.적용법률", ["ID", "법조", "행위", "법정형", "유의사항"], [14, 30, 50, 34, 44],
          [(l["id"], l["name"], l["what"], l["penalty"], l["note"]) for l in d["laws"]])

    rc = d["repeat_check"]
    rows = [("근거", "", rc["law"], "")]
    for q in rc["questions"]:
        if "result" in q:
            out = f"예 → {q['result']['yes']}\n아니오 → {q['result']['no']}"
        else:
            out = f"'{'예' if q['stop_if'] == 'yes' else '아니오'}'이면 중단: {q['stop_msg']}"
        rows.append((q["id"], q["text"], q["help"], out))
    for t in rc["ok_common"]:
        rows.append(("종결 시 공통", "", t, rc["ok_ref"]))
    for sg in rc["stages"]:
        rows.append((sg["stage"], f"{sg['name']}\n({sg['who']})", f"대상: {sg['when']}\n" + numbered([x["text"] for x in sg["steps"]]),
                     "\n".join(x["ref"] for x in sg["steps"])))
    for n in rc["notes"]:
        rows.append(("참고", "", n["text"], n["ref"]))
    sheet(wb, "6.반복민원 종결판단", ["구분", "항목", "내용", "처리·근거"], [12, 30, 70, 40], rows)

    sheet(wb, "7.보호·지원", ["지원 항목", "내용", "근거"], [16, 70, 34],
          [(x["item"], x["content"], x["basis"]) for x in d["support"]])

    k = d["complaint_kit"]
    rows = [(p["step"], p["who"], p["what"]) for p in k["procedure"]]
    rows += [("증거", "", e) for e in k["evidence"]]
    rows += [("유의사항", "", c) for c in k["cautions"]]
    rows += [("근거", "", k["ref"])]
    sheet(wb, "8.법적대응 준비", ["구분", "주체", "내용"], [18, 24, 80], rows)

    sheet(wb, "9.서식·멘트", ["ID", "서식명", "내용", "근거"], [6, 24, 90, 18],
          [(t["id"], t["name"], t["text"], t["ref"]) for t in d["templates"]])

    u = d["unlisted"]
    sheet(wb, "10.목록에 없는 상황", ["순서", "내용", "근거"], [6, 80, 26],
          [("안내", u["intro"], "")] + [(i + 1, x["text"], x["ref"]) for i, x in enumerate(u["steps"])])

    b = d.get("basics")
    if b:
        rows = [(sec["title"], i + 1, x["text"], x["ref"]) for sec in b["sections"] for i, x in enumerate(sec["items"])]
        sheet(wb, "11.응대 기본", ["구분", "번호", "내용", "근거"], [24, 6, 80, 30], rows)
        e = b["expressions"]
        sheet(wb, "12.배려 표현", ["무심코 쓰는 표현", "민원인을 배려하는 표현", "근거"], [26, 70, 24],
              [(x["before"], "\n또는 ".join(x["after"]), e["ref"]) for x in e["items"]])
        ds = b["disability"]
        rows = [("공통", "", "\n".join(ds["intro"]), ds["ref"])]
        rows += [(t["name"], i + 1, x, ds["ref"]) for t in ds["types"] for i, x in enumerate(t["items"])]
        sheet(wb, "13.장애인 응대", ["구분", "번호", "내용", "근거"], [16, 6, 80, 24], rows)
    if d.get("faq"):
        rows = [(f["id"], f["channel"], f["q"], "\n".join(f["a"]),
                 "\n".join(f"[{x['label']}] {x['text']}" for x in f.get("scripts", [])),
                 ", ".join(f"{s} {sit[s]['name']}" for s in f["situations"]), f["ref"]) for f in d["faq"]]
        sheet(wb, "14.질의응답", ["ID", "구분", "질문", "답변", "멘트", "연결 상황", "근거"], [6, 8, 30, 60, 36, 30, 24], rows)
    if d.get("types"):
        tm = d["types_meta"]
        rows = [("의미", "", tm["meaning"], "", tm["ref"])]
        rows += [(t["group"], t["name"], "\n".join(f"{x['name']}: {x['desc']}" for x in t["items"]), " / ".join(t["response"]), t["ref"]) for t in d["types"]]
        rows += [("상황 연결", "", "\n".join(f"{s['id']} {s['name']}: {', '.join(s.get('types', []))}" for s in d["situations"]), "", "")]
        sheet(wb, "15.특이민원 유형", ["구분", "유형", "내용", "대응 방안", "근거"], [12, 14, 70, 30, 26], rows)

    c = d.get("care")
    if c:
        rows = [("소개", "", c["intro"], "")]
        rows += [(c["urgent"]["title"], i + 1, x["text"], x["ref"]) for i, x in enumerate(c["urgent"]["items"])]
        for k in c["checks"]:
            rows.append((k["title"], "척도", f"{k['scale']} · {k['period']} · 선택지: {' / '.join(k['options'])} (0~{len(k['options']) - 1}점)", k["ref"]))
            rows += [(k["title"], i + 1, q["text"] + (" [역채점]" if q.get("reverse") else "") + (" [응답 시 별도 안내]" if q.get("critical") else ""), "") for i, q in enumerate(k["items"])]
            rows += [(k["title"], "구간", f"{b['min']}~{b['max']}점 {b['label']}: {b['msg']}", "") for b in k["bands"]]
            if k.get("table_note"):
                rows.append((k["title"], "주석", k["table_note"], ""))
            if k.get("critical_msg"):
                rows.append((k["title"], "9번 응답 시", k["critical_msg"], ""))
        rows.append(("점검 안내", "", c["check_note"], ""))
        for g in (c["requests"], c["managers"]):
            rows += [(g["title"], i + 1, x["text"], x["ref"]) for i, x in enumerate(g["items"])]
        rows.append(("상황 화면 버튼 설명", "", c["link_desc"], ""))
        sheet(wb, "16.마음 돌봄", ["구분", "번호", "내용", "근거"], [22, 8, 80, 30], rows)

    wb.save(OUT)
    print(f"생성 완료: {OUT.name}")


if __name__ == "__main__":
    main()
