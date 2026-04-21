#!/usr/bin/env python3
"""
HwpxReport — HWPX 보고서 빌더.

python-hwpx의 HwpxDocument를 래핑해 AI가 XML을 직접 건드리지 않고
구조화된 보고서를 안정적으로 생성할 수 있도록 한다.

사용법:
    from scripts.hwpx_report import HwpxReport   # 스킬 내부에서
    # 또는
    sys.path.insert(0, str(SKILL_DIR / "scripts"))
    from hwpx_report import HwpxReport            # 프로젝트에서

빠른 예:
    report = HwpxReport("피지컬 AI 분석 보고서", subtitle="2026-04-21")
    report.heading1("1. 개요")
    report.body("피지컬 AI는 ...")
    report.table(["항목", "내용"], [["시장", "300조"]])
    report.save("report.hwpx")
"""

from __future__ import annotations

from pathlib import Path
from hwpx import HwpxDocument


class HwpxReport:
    """HWPX 보고서를 구조적으로 구성하는 빌더.

    모든 메서드는 self를 반환하므로 체인 호출이 가능하다.
    저장은 반드시 save() 또는 to_bytes()로 마친다.
    """

    def __init__(self, title: str = "", subtitle: str = "", meta: str = ""):
        """
        Args:
            title:    문서 제목. 비워두면 제목 문단을 생략한다.
            subtitle: 부제목 (선택).
            meta:     출처·날짜 등 메타 정보 한 줄 (선택).
        """
        self._doc = HwpxDocument.new()
        if title:
            self._doc.add_paragraph(f"【 {title} 】")
        if subtitle:
            self._doc.add_paragraph(subtitle)
        if meta:
            self._doc.add_paragraph(meta)
        if title or subtitle or meta:
            self._doc.add_paragraph("")

    # ── 문단 수준 ──────────────────────────────────────────────

    def heading1(self, text: str) -> "HwpxReport":
        """최상위 섹션 제목. 예: '1. 서론'"""
        self._doc.add_paragraph(f"■ {text}")
        return self

    def heading2(self, text: str) -> "HwpxReport":
        """하위 소제목. 예: '1-1. 배경'"""
        self._doc.add_paragraph(f"▶ {text}")
        return self

    def body(self, text: str) -> "HwpxReport":
        """본문 문단."""
        self._doc.add_paragraph(text)
        return self

    def bullet(self, items: list[str]) -> "HwpxReport":
        """글머리 기호(·) 목록."""
        for item in items:
            self._doc.add_paragraph(f"· {item}")
        return self

    def numbered(self, items: list[str]) -> "HwpxReport":
        """번호 목록."""
        for i, item in enumerate(items, 1):
            self._doc.add_paragraph(f"{i}. {item}")
        return self

    def blank(self, count: int = 1) -> "HwpxReport":
        """빈 줄 삽입."""
        for _ in range(count):
            self._doc.add_paragraph("")
        return self

    def divider(self) -> "HwpxReport":
        """구분선 역할의 문단."""
        self._doc.add_paragraph("─" * 40)
        return self

    # ── 표 ────────────────────────────────────────────────────

    def table(
        self,
        headers: list[str],
        rows: list[list[str]],
        caption: str = "",
    ) -> "HwpxReport":
        """헤더 + 데이터 행으로 구성된 표를 추가한다.

        Args:
            headers: 열 제목 리스트. 예: ["항목", "내용", "비고"]
            rows:    데이터 행 리스트. 각 행의 길이가 headers와 달라도 안전하게 처리한다.
            caption: 표 위에 표시할 캡션 (선택).
        """
        if caption:
            self._doc.add_paragraph(caption)

        tbl = self._doc.add_table(len(rows) + 1, len(headers))

        for col_idx, header in enumerate(headers):
            tbl.set_cell_text(0, col_idx, str(header))

        for row_idx, row in enumerate(rows):
            for col_idx in range(len(headers)):
                text = row[col_idx] if col_idx < len(row) else ""
                tbl.set_cell_text(row_idx + 1, col_idx, str(text))

        return self

    def key_value_table(
        self, data: dict[str, str], caption: str = ""
    ) -> "HwpxReport":
        """딕셔너리를 2열 표(항목 | 내용)로 추가한다."""
        rows = [[k, v] for k, v in data.items()]
        return self.table(["항목", "내용"], rows, caption=caption)

    # ── 저장 ──────────────────────────────────────────────────

    def save(self, path: str | Path) -> Path:
        """HWPX 파일로 저장하고 절대 경로를 반환한다.
        디렉터리가 없으면 자동 생성한다.
        """
        output = Path(path)
        output.parent.mkdir(parents=True, exist_ok=True)
        self._doc.save_to_path(str(output))
        print(f"[OK] 저장 완료: {output.resolve()}")
        return output

    def to_bytes(self) -> bytes:
        """파일 저장 없이 바이트로 반환한다. (API 전송·테스트용)"""
        return self._doc.to_bytes()
