"""docx2hwp: fill a Hangul (HWP) template with the content of a Word (docx) report.

usage:
  python -m docx2hwp 양식.hwp 보고서.docx -o 결과.hwp [--pdf 결과.pdf] [options]
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile

from .builder import BuildError, Builder
from .check import check_hwp, pdf_contains, render_pages
from .hancom import Hangul

PROFILE_DIR = os.path.join(os.path.dirname(__file__), "profiles")


def load_profile(name_or_path: str) -> dict:
    path = name_or_path if os.path.isfile(name_or_path) else os.path.join(PROFILE_DIR, name_or_path + ".json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(prog="docx2hwp", description="Word 보고서를 한글 양식(hwp)에 맞춰 옮깁니다.")
    ap.add_argument("template", help="양식 파일 (.hwp 또는 .hwpx)")
    ap.add_argument("docx", help="옮길 Word 파일 (.docx)")
    ap.add_argument("-o", "--output", required=True, help="결과 .hwp (또는 .hwpx) 경로")
    ap.add_argument("--pdf", help="확인용 PDF도 저장할 경로")
    ap.add_argument("--profile", default="rne2026", help="양식 프로필 이름 또는 JSON 경로 (기본: rne2026)")
    ap.add_argument("--split-title", choices=["auto", "yes", "no"], default="auto",
                    help="초록이 길어 표지 표가 잘릴 때 Abstract 행에서 표를 나눌지 (기본: auto = 잘리면 나눔)")
    ap.add_argument("--journal", action="append", default=[],
                    help="참고 문헌에서 기울임으로 표시할 학술지/책 이름 (여러 번 지정 가능, 자동 인식이 틀릴 때)")
    ap.add_argument("--preview", help="결과 PDF의 각 쪽을 PNG로 저장할 폴더")
    ap.add_argument("--show", action="store_true", help="한글 창을 보이게 실행")
    ap.add_argument("--keep-temp", action="store_true", help="중간 파일(HWPX)을 지우지 않음")
    ap.add_argument("-f", "--force", action="store_true", help="결과 파일이 이미 있으면 덮어씀")
    a = ap.parse_args(argv)

    template, docx, out = (os.path.abspath(p) for p in (a.template, a.docx, a.output))
    for p in (template, docx):
        if not os.path.isfile(p):
            ap.error(f"파일이 없습니다: {p}")
    if out in (template, docx) or (a.pdf and os.path.abspath(a.pdf) in (template, docx)):
        ap.error("결과 파일이 입력 파일과 같습니다. 원본을 덮어쓰지 않도록 다른 이름을 쓰세요.")
    for p in filter(None, (out, a.pdf and os.path.abspath(a.pdf))):
        if os.path.exists(p) and not a.force:
            ap.error(f"이미 있는 파일입니다 (덮어쓰려면 -f): {p}")
    if os.path.splitext(out)[1].lower() not in (".hwp", ".hwpx"):
        ap.error("결과 파일 확장자는 .hwp 또는 .hwpx 이어야 합니다.")
    profile = load_profile(a.profile)

    tmp = tempfile.mkdtemp(prefix="docx2hwp_")
    hwp = None
    try:
        print("한글 실행 중... ('파일 접근 허용' 창이 뜨면 [모두 허용]을 누르세요)")
        hwp = Hangul(visible=a.show)
        if template.lower().endswith(".hwpx"):
            tpl_x = template
        else:
            tpl_x = os.path.join(tmp, "template.hwpx")
            hwp.convert(template, [tpl_x])

        pdf = os.path.abspath(a.pdf) if a.pdf else os.path.join(tmp, "result.pdf")
        built = os.path.join(tmp, "result.hwpx")

        def run(split: bool):
            b = Builder(tpl_x, docx, profile, split_title=split, journals=a.journal)
            stats = b.build(built)
            targets = [out] if out.lower().endswith(".hwp") else []
            if out.lower().endswith(".hwpx"):
                shutil.copyfile(built, out)
            pages = hwp.convert(built, targets + [pdf])
            return b, stats, pages

        split = a.split_title == "yes"
        b, stats, pages = run(split)
        if a.split_title == "auto" and not split:
            tail = b.abstract_en_tail.strip()[-40:]
            if not tail or not tail.isascii() or not pdf_contains(pdf, tail):
                print("표지 표의 영문 초록이 첫 쪽에서 잘려서, Abstract 행에서 표를 나눠 다시 만듭니다.")
                b, stats, pages = run(True)

        print(f"완료: {out}  ({pages}쪽)")
        print("  그림 {figures}, 표 {tables}, 수식 {equations}, 참고문헌 {references}, 본문 문단 {paragraphs}".format(**stats))
        if out.lower().endswith(".hwp"):
            info = check_hwp(out)
            print(f"  HWP 확인: OLE={info['ole']} 구형={info['legacy']} BinData={info.get('bindata')} "
                  f"미리보기={info.get('preview')} 요약정보={info.get('summary')} 크기={info['size']:,}B")
        if a.pdf:
            print(f"  PDF: {pdf}")
        if a.preview:
            n = render_pages(pdf, a.preview)
            print(f"  쪽 미리보기 {n}장: {a.preview}")
        for w in b.warnings:
            print("  주의:", w)
        return 0
    except BuildError as e:
        print("양식 처리 실패:", e, file=sys.stderr)
        return 2
    finally:
        if hwp is not None:
            hwp.quit()
        if a.keep_temp:
            print("  중간 파일:", tmp)
        else:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
