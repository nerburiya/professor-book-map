"""엑셀(원자료) + wiki/보충.json + wiki/주제/*.md -> docs/data.js, wiki/index.md

사용: python build.py [엑셀파일]   (필요: pip install openpyxl)
연결이 깨졌거나 주제가 없는 책이 있으면 아무것도 쓰지 않고 멈춘다.
"""
import json, re, sys, zipfile
from collections import Counter
from pathlib import Path
import xml.etree.ElementTree as ET
import openpyxl

ROOT = Path(__file__).parent
TRACKS = ["인문", "사회", "교육", "예체능", "자연", "공학", "의약"]


def rows(ws):
    ws.reset_dimensions()  # 파일에 적힌 범위 정보가 실제와 달라 openpyxl 일반 모드로는 열리지 않음
    return ws.iter_rows()


def links(xlsx, path):
    """시트의 {셀주소: URL}. 읽기 전용 모드는 하이퍼링크를 주지 않아 XML에서 직접 읽는다."""
    rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    path = path.lstrip("/")
    folder, name = path.rsplit("/", 1)
    with zipfile.ZipFile(xlsx) as z:
        rel = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read(f"{folder}/_rels/{name}.rels"))}
        return {h.get("ref").split(":")[0]: rel[h.get(rid)]
                for h in ET.fromstring(z.read(path)).iter() if h.tag.endswith("}hyperlink") and h.get(rid)}


def read_xlsx(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    ws = wb["전체 도서"]
    url = links(xlsx, ws._worksheet_path)
    books, people = {}, {}
    for r in rows(ws):
        v = [c.value for c in r]
        if len(v) < 11 or v[1] not in TRACKS:
            continue
        no, track, dept, title, kw, author, univ, pub, year, src, check = v[:11]
        books[no] = dict(id=no, track=track, dept=dept, title=str(title).strip(), author=author.strip(), pub=pub, year=year,
                         kw=[] if kw == "확인 중" else [k.strip() for k in kw.split(",")],
                         src=src, url=url.get(f"J{r[0].row}", "").replace("//w-ww.", "//www."))  # 엑셀의 주소 오타
        people.setdefault(author.strip(), dict(univ=univ, check=check))
    for no, add in json.loads((ROOT / "wiki/보충.json").read_text(encoding="utf-8")).items():
        if "제외" in add:
            del books[int(no)]
            continue
        b = books[int(no)]  # 엑셀 값이 "확인 중"일 때만 채운다. 엑셀을 고치면 엑셀이 우선.
        if "kw" in add:
            b["kw"] = b["kw"] or add["kw"].split(", ")
        if b["pub"] == "확인 중" and "pub" in add:
            b.update(pub=add["pub"], year=add["year"])
        for k in ("title", "url"):
            if k in add and b[k] == add[k]["엑셀"]:
                b[k] = add[k]["바로잡음"]
    for t in TRACKS:
        for r in rows(wb[t]):
            v = [c.value for c in r]
            if len(v) >= 8 and v[0] and v[6]:
                name, _, field = str(v[0]).partition("\n")
                if name.strip() in people:
                    people[name.strip()].update(field=field.strip(), aff=" ".join(str(v[1]).split()), q=v[6], who=v[7])
    return books, people


def read_themes():
    out = {}
    for p in sorted((ROOT / "wiki/주제").glob("*.md")):
        s = p.read_text(encoding="utf-8")
        out[p.stem] = dict(desc=s.split("\n## ")[0].split("\n", 1)[1].strip(),
                           rel=re.findall(r"^- \[\[(.+?)\]\]", s, re.M),
                           books=[(int(n), rest) for n, rest in re.findall(r"^- #(\d+) (.+)$", s, re.M)])
    return out


def lint(books, people, themes):
    err = []
    for n, t in themes.items():
        err += [f"{n}: 없는 주제 [[{r}]]" for r in t["rel"] if r not in themes or r == n]
        for i, rest in t["books"]:
            if i not in books:
                err.append(f"{n}: 없는 책 번호 #{i}")
            elif rest != f"{books[i]['title']} ({books[i]['author']})":
                err.append(f"{n}: #{i} 제목이 엑셀과 다름 ({rest})")
        err += [f"{n}: #{i} 중복" for i, c in Counter(i for i, _ in t["books"]).items() if c > 1]
    used = {i for t in themes.values() for i, _ in t["books"]}
    err += [f"주제 없는 책 #{i} {b['title']}" for i, b in books.items() if i not in used]
    err += [f"책 링크 이상 #{i}" for i, b in books.items() if not b["url"].startswith("https://")]
    err += [f"탐구 질문 없는 교수 {n}" for n, p in people.items() if not p.get("q")]
    return err


def main():
    found = sys.argv[1:] or [p for p in ROOT.glob("*.xlsx") if not p.name.startswith("~")]
    if len(found) != 1:
        sys.exit("엑셀 파일을 하나만 두거나 경로를 적어 주세요.")
    books, people = read_xlsx(found[0])
    themes = read_themes()
    err = lint(books, people, themes)
    if err or not books:
        sys.exit("\n".join(err) or "읽은 책이 없습니다.")
    data = dict(tracks=TRACKS, books=list(books.values()), people=people,
                themes={n: dict(desc=t["desc"], rel=t["rel"], books=[i for i, _ in t["books"]]) for n, t in themes.items()})
    js = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    (ROOT / "docs/data.js").write_text(f"const DATA={js};\n", encoding="utf-8", newline="\n")
    idx = f"# 색인\n\n도서 {len(books)}권, 교수 {len(people)}명, 주제 {len(themes)}개. build.py가 만드는 파일이므로 직접 고치지 않는다.\n\n"
    idx += "".join(f"- [[{n}]] ({len(t['books'])}권): {t['desc']}\n" for n, t in themes.items())
    (ROOT / "wiki/index.md").write_text(idx, encoding="utf-8", newline="\n")
    print(f"도서 {len(books)} · 교수 {len(people)} · 주제 {len(themes)}")


if __name__ == "__main__":
    main()
