"""PDF 페이지별 분할: 폴더 안의 PDF를 페이지마다 파일 1개로 나누고,
각 페이지에서 'H.B/L No' 값을 읽어 그 값을 파일명으로 쓴다.
(H.B/L No를 못 찾으면 '<PDF 이름>_페이지번호'로 저장)

사용법
  python PDF페이지분할.py                  -> 이 파일 옆의 'PDF 분리' 폴더(없으면 이 파일이 있는 폴더) 안 모든 PDF를 분할
  python PDF페이지분할.py 경로\\파일.pdf     -> 지정한 PDF 하나만 분할
  python PDF페이지분할.py 경로\\폴더         -> 지정한 폴더 안의 모든 PDF 분할

결과: 입력 폴더 안의 '분할결과\\<PDF 이름>\\<H.B/L No>.pdf'
필요 패키지: pip install pypdf
"""
import re
import sys
from pathlib import Path

from pypdf import PdfReader, PdfWriter

BASE = Path(__file__).resolve().parent
# 'PDF 분리' 하위 폴더가 있으면 그것을, 없으면 스크립트가 있는 폴더 자체를 대상으로 한다
DEFAULT_DIR = BASE / "PDF 분리" if (BASE / "PDF 분리").is_dir() else BASE

HBL_RE = re.compile(r"H\.?\s*B\s*/\s*L\s*No\.?\s*[:：]?\s*([A-Za-z0-9][A-Za-z0-9\-_./]*)")
STOP_WORDS = {"consignee", "shipper", "notify"}  # 값이 비어 다음 항목명이 잡힌 경우 제외
BAD_CHARS = re.compile(r'[\\/:*?"<>|\s]+')


def find_hbl(text: str):
    for m in HBL_RE.finditer(text):
        value = m.group(1).strip(".")
        if value.lower() not in STOP_WORDS:
            return BAD_CHARS.sub("_", value)  # 파일명에 못 쓰는 문자(/ 등)는 _로 바꿈
    return None


def split_pdf(pdf_path: Path, out_root: Path) -> int:
    reader = PdfReader(str(pdf_path))
    if reader.is_encrypted:
        if reader.decrypt("") == 0:  # 빈 암호로 열리는 경우만 처리
            print(f"  건너뜀(암호 필요): {pdf_path.name}")
            return 0
    total = len(reader.pages)
    out_dir = out_root / pdf_path.stem
    out_dir.mkdir(parents=True, exist_ok=True)
    width = max(3, len(str(total)))
    used = {}
    for i, page in enumerate(reader.pages, 1):
        name = find_hbl(page.extract_text() or "")
        if name is None:
            name = f"{pdf_path.stem}_{i:0{width}d}"
            print(f"  [{i}페이지] H.B/L No를 찾지 못해 '{name}'로 저장")
        if name in used:  # 같은 번호가 또 나오면 _2, _3 ... 붙임
            used[name] += 1
            name = f"{name}_{used[name]}"
        else:
            used[name] = 1
        writer = PdfWriter()
        writer.add_page(page)
        with open(out_dir / f"{name}.pdf", "wb") as f:
            writer.write(f)
        print(f"  [{i}/{total}] {name}.pdf")
    print(f"  {pdf_path.name}: {total}페이지 -> {out_dir}")
    return total


def main():
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_DIR
    if target.is_file():
        files, out_root = [target], target.parent / "분할결과"
    elif target.is_dir():
        files = sorted(p for p in target.iterdir()
                       if p.is_file() and p.suffix.lower() == ".pdf")
        out_root = target / "분할결과"
    else:
        sys.exit(f"경로를 찾을 수 없습니다: {target}")
    if not files:
        sys.exit(f"분할할 PDF가 없습니다: {target}")

    print(f"{len(files)}개 PDF 분할 시작")
    done = failed = 0
    for pdf in files:
        try:
            done += 1 if split_pdf(pdf, out_root) else 0
        except Exception as e:
            failed += 1
            print(f"  실패: {pdf.name} ({e})")
    print(f"완료: 성공 {done}개, 실패 {failed}개")


if __name__ == "__main__":
    main()
