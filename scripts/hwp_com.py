"""
한컴오피스 COM 자동화 헬퍼 (Windows 전용)

한컴오피스가 설치되어 있을 때 HWPFrame.HwpObject COM을 사용해
가장 빠르고 안정적으로 .hwp/.hwpx를 생성·편집·변환한다.
한글이 직접 저장하므로 OWPML 스키마 오류가 발생하지 않는다.

요구사항:
    pip install pywin32
    한컴오피스 2018+ 설치

사용 예:
    from hwp_com import HwpCom

    with HwpCom(visible=False) as hwp:
        hwp.new()
        hwp.insert_text("안녕하세요\\n두번째 줄입니다.")
        hwp.save_as(r"C:\\out\\result.hwpx", fmt="HWPX")

    # docx/hwp → hwpx 변환
    with HwpCom() as hwp:
        hwp.open(r"C:\\in\\source.docx")
        hwp.save_as(r"C:\\out\\result.hwpx", fmt="HWPX")

    # 템플릿 치환
    with HwpCom() as hwp:
        hwp.open(r"C:\\tpl\\template.hwpx")
        hwp.replace_all("{이름}", "홍길동")
        hwp.replace_all("{날짜}", "2026-04-22")
        hwp.save_as(r"C:\\out\\filled.hwpx", fmt="HWPX")
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Optional


class HwpCom:
    """HWPFrame.HwpObject COM 래퍼.

    보안 모듈(FilePathCheckerModule)을 자동 등록해 파일 경로 경고창을
    차단한다. 모듈 등록이 실패하면 SetMessageBoxMode 폴백을 사용한다.
    """

    # 저장 포맷 상수 (한컴 문서 기준)
    FORMAT_HWP = "HWP"
    FORMAT_HWPX = "HWPX"
    FORMAT_PDF = "PDF"
    FORMAT_DOCX = "DOCX"
    FORMAT_HTML = "HTML"
    FORMAT_TXT = "TEXT"

    def __init__(self, visible: bool = False, register_security: bool = True):
        try:
            import win32com.client  # type: ignore
        except ImportError as e:
            raise RuntimeError(
                "pywin32가 필요합니다: pip install pywin32"
            ) from e

        self._win32com = win32com.client
        self.hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
        self._registered = False

        if register_security:
            self._register_security_module()

        try:
            self.hwp.XHwpWindows.Item(0).Visible = bool(visible)
        except Exception:
            pass

    def _register_security_module(self) -> None:
        """FilePathCheckerModule을 등록해 보안 대화상자를 억제한다.

        등록에 실패하면 SetMessageBoxMode(0xFFFFFF)로 메시지박스를
        최대한 자동 처리한다.
        """
        try:
            self.hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
            self._registered = True
        except Exception:
            try:
                # 비트 플래그: 0x00000020 = YesToAll 기본 선택 등 다수 적용
                self.hwp.SetMessageBoxMode(0xFFFFFF)
            except Exception:
                pass

    # --- 문서 단위 ---------------------------------------------------

    def new(self) -> None:
        """새 빈 문서를 연다."""
        self.hwp.Run("FileNew")

    def open(self, path: str | os.PathLike, fmt: Optional[str] = None) -> None:
        """파일을 연다. 포맷은 확장자로 자동 감지되며 필요 시 명시한다."""
        p = str(Path(path).resolve())
        if not Path(p).exists():
            raise FileNotFoundError(p)
        if fmt:
            self.hwp.Open(p, fmt, "")
        else:
            self.hwp.Open(p)

    def save_as(self, path: str | os.PathLike, fmt: str = "HWPX") -> str:
        """지정 포맷으로 저장한다. 반환값은 절대경로."""
        p = str(Path(path).resolve())
        Path(p).parent.mkdir(parents=True, exist_ok=True)
        ok = self.hwp.SaveAs(p, fmt, "")
        if not ok:
            raise RuntimeError(f"SaveAs 실패: {p} ({fmt})")
        return p

    def save(self) -> None:
        """현재 열린 문서를 원본 경로에 저장한다."""
        self.hwp.Save()

    # --- 편집 명령 ---------------------------------------------------

    def insert_text(self, text: str) -> None:
        """커서 위치에 텍스트를 삽입한다. '\\n'은 문단 나눔으로 변환된다."""
        parts = str(text).split("\n")
        for i, part in enumerate(parts):
            if part:
                pset = self.hwp.HParameterSet.HInsertText
                self.hwp.HAction.GetDefault("InsertText", pset.HSet)
                pset.Text = part
                self.hwp.HAction.Execute("InsertText", pset.HSet)
            if i < len(parts) - 1:
                self.hwp.Run("BreakPara")

    def replace_all(self, find: str, replace: str, match_case: bool = False) -> int:
        """문서 전체에서 find를 replace로 치환한다. 치환 건수를 반환."""
        pset = self.hwp.HParameterSet.HFindReplace
        self.hwp.HAction.GetDefault("AllReplace", pset.HSet)
        pset.FindString = find
        pset.ReplaceString = replace
        pset.IgnoreMessage = 1
        pset.Direction = 0  # Forward
        pset.WholeWordOnly = 0
        pset.UseWildCards = 0
        pset.MatchCase = 1 if match_case else 0
        pset.ReplaceMode = 1  # 모두 바꾸기
        ok = self.hwp.HAction.Execute("AllReplace", pset.HSet)
        return int(ok)

    def move_to_end(self) -> None:
        """문서 끝으로 커서 이동."""
        self.hwp.Run("MoveDocEnd")

    def run(self, action: str) -> None:
        """임의의 Run 매크로 이름을 실행한다.

        예: run('BreakPara'), run('SelectAll'), run('TableCreate')
        """
        self.hwp.Run(action)

    # --- 변환 헬퍼 ---------------------------------------------------

    def convert(
        self,
        src: str | os.PathLike,
        dst: str | os.PathLike,
        dst_fmt: str = "HWPX",
    ) -> str:
        """src를 열어서 dst로 저장한다. docx/hwp/hwpx ↔ 상호 변환."""
        self.open(src)
        return self.save_as(dst, fmt=dst_fmt)

    # --- 종료 --------------------------------------------------------

    def quit(self) -> None:
        try:
            self.hwp.Clear(1)  # 저장 없이 현재 문서 비우기
        except Exception:
            pass
        try:
            self.hwp.Quit()
        except Exception:
            pass

    def __enter__(self) -> "HwpCom":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.quit()


def create_hwpx(text: str, out_path: str | os.PathLike) -> str:
    """한 줄 편의 함수: 텍스트 블록을 받아 hwpx 파일로 저장."""
    with HwpCom(visible=False) as hwp:
        hwp.new()
        hwp.insert_text(text)
        return hwp.save_as(out_path, fmt="HWPX")


if __name__ == "__main__":
    # 간단 데모: 실행 시 ./_hwp_com_demo.hwpx 생성
    out = create_hwpx(
        "COM 자동화 데모\n두 번째 문단입니다.",
        Path(__file__).with_name("_hwp_com_demo.hwpx"),
    )
    print(f"저장됨: {out}")
