#!/usr/bin/env python3
"""HwpxReport 빌더로 구조화된 보고서를 생성하는 예제."""

from __future__ import annotations

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from hwpx_report import HwpxReport

output_path = Path(__file__).resolve().parent / "out" / "04_report.hwpx"
output_path.parent.mkdir(parents=True, exist_ok=True)

report = HwpxReport(
    title="피지컬 AI(Physical AI) 동향 분석 보고서",
    subtitle="로보틱스·자율주행·산업 자동화를 중심으로",
    meta="작성일: 2026-04-21  |  작성: AI 분석팀",
)

report.heading1("1. 개요")
report.body(
    "피지컬 AI는 디지털 AI가 현실 물리 세계와 상호작용하도록 설계된 "
    "차세대 인공지능 기술 분야로, 2030년까지 글로벌 시장 규모가 약 300조 원에 "
    "달할 것으로 전망된다."
)
report.blank()

report.heading1("2. 주요 기술 분류")
report.table(
    headers=["기술 분야", "핵심 기업", "적용 사례", "성숙도"],
    rows=[
        ["휴머노이드 로봇", "Tesla, Figure AI", "공장 조립, 물류", "초기~중기"],
        ["자율주행 차량", "Waymo, 현대모비스", "완전 자율주행 L4+", "중기"],
        ["산업용 로봇 AI", "ABB, 두산로보틱스", "정밀 제조, 검사", "성숙"],
    ],
)
report.blank()

report.heading1("3. 국내외 현황")
report.heading2("3-1. 글로벌 동향")
report.bullet([
    "엔비디아 'GR00T': 휴머노이드 로봇 범용 학습 모델 공개",
    "테슬라 옵티머스 Gen-2: 기가팩토리 내 실제 업무 투입",
    "중국 BYD·화웨이: 자율주행 L3 대량 양산 발표",
])
report.blank()

report.heading2("3-2. 국내 동향")
report.table(
    headers=["기업", "분야", "주요 내용"],
    rows=[
        ["현대자동차", "로보틱스", "보스턴다이내믹스 아틀라스 상용화 로드맵"],
        ["삼성전자", "AI칩", "NPU 자체 개발 및 로봇 AI 적용"],
        ["두산로보틱스", "협동 로봇", "AI 비전 기반 협동로봇 유럽 진출"],
    ],
)
report.blank()

report.heading1("4. 시장 전망")
report.key_value_table({
    "글로벌 시장 규모 (2026E)": "약 120조 원",
    "글로벌 시장 규모 (2030E)": "약 300조 원",
    "연평균 성장률(CAGR)": "약 26%",
    "핵심 투자 분야": "휴머노이드 로봇, 자율주행 SW, 엣지 AI 칩",
})
report.blank()

report.heading1("5. 핵심 시사점")
report.numbered([
    "2026~2028년이 피지컬 AI 상용화의 핵심 분기점이 될 전망이다.",
    "국내 기업은 반도체·로봇·플랫폼 레이어에서 글로벌 경쟁력을 확보해야 한다.",
    "AI 학습 데이터의 물리 세계 확장(시뮬레이션·디지털 트윈)이 기술 격차를 결정한다.",
])

report.blank()
report.divider()
report.body("※ 본 보고서는 공개 자료 기반 분석이며, 투자 권유 목적이 아닙니다.")

report.save(output_path)
