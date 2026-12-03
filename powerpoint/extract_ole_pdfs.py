import argparse
from pathlib import Path
import re
import sys
import zipfile


def extract_pdf_bytes(data: bytes) -> bytes | None:
  """바이너리 데이터에서 %PDF- 헤더부터 마지막 %%EOF까지의 PDF 바이트열을 추출합니다."""
  start = data.find(b"%PDF-")
  if start == -1:
    return None

  eof_matches = list(re.finditer(rb"%%EOF", data[start:]))
  if eof_matches:
    end = start + eof_matches[-1].end()
    # %%EOF 뒤의 개행 문자(\r, \n) 포함 처리
    while end < len(data) and data[end : end + 1] in (b"\r", b"\n"):
      end += 1
    return data[start:end]

  return data[start:]


def extract_ole_pdfs_from_pptx(
    pptx_path: Path, out_dir: Path | None = None
) -> None:
  if not pptx_path.is_file():
    print(
        f"[오류] 파일을 찾을 수 없습니다: {pptx_path}",
        file=sys.stderr,
    )
    sys.exit(1)

  # 출력 폴더 미지정 시 pptx 파일명 기반 폴더 생성 (예: sample_extracted_pdfs)
  if out_dir is None:
    out_dir = pptx_path.parent / f"{pptx_path.stem}_extracted_pdfs"
  out_dir.mkdir(parents=True, exist_ok=True)

  extracted_count = 0
  skipped_files: list[str] = []

  with zipfile.ZipFile(pptx_path, "r") as zf:
    # ppt/embeddings/oleObject*.bin 패턴 필터링 (대소문자 무관하게 매칭)
    bin_entries = sorted(
        name
        for name in zf.namelist()
        if name.lower().startswith("ppt/embeddings/oleobject")
        and name.lower().endswith(".bin")
    )

    if not bin_entries:
      print("ppt/embeddings/ 경로에 oleObject*.bin 파일이 없습니다.")
      return

    print(f"대상 PPTX: {pptx_path}")
    print(f"발견된 oleObject*.bin 개수: {len(bin_entries)}개\n")

    for entry in bin_entries:
      raw_data = zf.read(entry)
      pdf_bytes = extract_pdf_bytes(raw_data)

      stem_name = Path(entry).stem  # 예: oleObject1
      if pdf_bytes:
        out_pdf = out_dir / f"{stem_name}.pdf"
        out_pdf.write_bytes(pdf_bytes)
        extracted_count += 1
        print(f"[성공] {entry} -> {out_pdf} ({len(pdf_bytes):,} bytes)")
      else:
        skipped_files.append(entry)
        print(f"[건너뜀] {entry} (내부에서 %PDF- 시그니처를 찾지 못함)")

  print("\n--- 처리 결과 요약 ---")
  print(f"추출 성공: {extracted_count}개 / 전체: {len(bin_entries)}개")
  print(f"저장 경로: {out_dir.resolve()}")

  if skipped_files:
    print(
        "미추출 파일(PDF가 아닌 다른 OLE 개체이거나 압축/암호화된 스트림일 수"
        " 있음):"
    )
    for f in skipped_files:
      print(f"  - {f}")


def main() -> None:
  parser = argparse.ArgumentParser(
      description=(
          "PPTX 내부 ppt/embeddings/oleObject*.bin에서 PDF를 추출합니다."
      )
  )
  parser.add_argument("pptx", type=Path, help="입력 .pptx 파일 경로")
  parser.add_argument(
      "-o",
      "--out-dir",
      type=Path,
      default=None,
      help="추출된 PDF를 저장할 폴더 경로 (기본값: <pptx파일명>_extracted_pdfs)",
  )
  args = parser.parse_args()

  extract_ole_pdfs_from_pptx(args.pptx, args.out_dir)


if __name__ == "__main__":
  main()