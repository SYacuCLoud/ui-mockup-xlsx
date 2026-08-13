# -*- coding: utf-8 -*-
"""XLSX를 PDF와 페이지별 PNG로 렌더링해 시각 검사를 돕는다.

사용법:
    python verify_xlsx.py "출력.xlsx" "렌더링-결과"

두 번째 인수로 지정한 폴더 아래에 실행별 새 폴더를 만든다. 기존 파일은
삭제하거나 덮어쓰지 않는다.
"""

import argparse
from datetime import datetime
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile


SOFFICE_CANDIDATES = (
    "soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
)


def find_soffice():
    """PATH와 일반 설치 경로에서 LibreOffice 실행 파일을 찾는다."""
    for candidate in SOFFICE_CANDIDATES:
        path = Path(candidate)
        if path.is_absolute() and path.exists():
            return str(path)
        found = shutil.which(candidate)
        if found:
            return found
    return None


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("xlsx", type=Path, help="렌더링할 XLSX 또는 XLSM 파일")
    parser.add_argument("output_root", type=Path, help="실행별 결과 폴더를 만들 상위 폴더")
    parser.add_argument("--scale", type=float, default=1.5, help="PNG 렌더링 배율 (기본: 1.5)")
    return parser.parse_args()


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    args = parse_args()
    xlsx = args.xlsx.expanduser().resolve()
    if not xlsx.is_file():
        print(f"파일을 찾을 수 없습니다: {xlsx}", file=sys.stderr)
        return 1
    if xlsx.suffix.lower() not in {".xlsx", ".xlsm"}:
        print(f"지원하지 않는 확장자입니다: {xlsx.suffix}", file=sys.stderr)
        return 1
    if args.scale <= 0:
        print("--scale은 양수여야 합니다.", file=sys.stderr)
        return 2

    soffice = find_soffice()
    if not soffice:
        print("LibreOffice(soffice)를 찾을 수 없습니다.", file=sys.stderr)
        return 1

    stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    run_dir = args.output_root.expanduser().resolve() / f"{xlsx.stem}-{stamp}"
    run_dir.mkdir(parents=True, exist_ok=False)

    with tempfile.TemporaryDirectory(prefix="ui-mockup-lo-") as profile:
        command = [
            soffice,
            f"-env:UserInstallation={Path(profile).as_uri()}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(run_dir),
            str(xlsx),
        ]
        try:
            completed = subprocess.run(
                command,
                check=True,
                capture_output=True,
                text=True,
                timeout=300,
            )
        except subprocess.CalledProcessError as exc:
            print("LibreOffice PDF 변환에 실패했습니다.", file=sys.stderr)
            if exc.stdout:
                print(exc.stdout.strip(), file=sys.stderr)
            if exc.stderr:
                print(exc.stderr.strip(), file=sys.stderr)
            return 1
        except subprocess.TimeoutExpired:
            print("LibreOffice PDF 변환이 300초 안에 끝나지 않았습니다.", file=sys.stderr)
            return 1

    pdf_path = run_dir / f"{xlsx.stem}.pdf"
    if not pdf_path.is_file():
        pdfs = list(run_dir.glob("*.pdf"))
        if len(pdfs) != 1:
            print("변환된 PDF를 식별할 수 없습니다.", file=sys.stderr)
            if completed.stdout:
                print(completed.stdout.strip(), file=sys.stderr)
            return 1
        pdf_path = pdfs[0]

    try:
        import pypdfium2
    except ImportError:
        print("pypdfium2와 Pillow가 필요합니다: pip install pypdfium2 Pillow", file=sys.stderr)
        print(f"PDF는 생성되었습니다: {pdf_path}")
        return 1

    document = pypdfium2.PdfDocument(str(pdf_path))
    images = []
    try:
        for index in range(len(document)):
            image_path = run_dir / f"p{index + 1:03d}.png"
            page = document[index]
            bitmap = page.render(scale=args.scale)
            bitmap.to_pil().save(image_path)
            images.append(image_path)
            page.close()
    finally:
        document.close()

    print(f"렌더링 완료: {len(images)}페이지")
    print(f"PDF: {pdf_path}")
    for image_path in images:
        print(f"PNG: {image_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
