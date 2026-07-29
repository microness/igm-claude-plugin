"""
4단계: 결과보고서(docx/pdf)에 삽입할 차트 2종을 이번 차수의 실제 데이터로 생성한다.
- 점수 분포 막대그래프 (문항① 10~1점 응답 인원)
- NPS 등급 구성 도넛차트 (Promoter/Passive/Detractor 비율)

매 실행마다 새로 생성해서 이전 차수 이미지가 재사용되지 않도록 한다.
결과보고서 템플릿의 표 4, 표 6 (플레이스홀더 텍스트 "[차트 자동 생성 영역 — ...]")
자리에 이 스크립트가 생성한 PNG를 실제 이미지로 교체 삽입한다 (docx 삽입은
docx 스킬/python-docx로 처리).
"""
from __future__ import annotations
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

def _pick_korean_font() -> str:
    """샌드박스/설치 환경마다 matplotlib 폰트 매니저가 인식하는 한글 폰트 패밀리명이
    다를 수 있어(.ttc 컬렉션은 등록된 패밀리명만 잡힘), 실제로 설치된 폰트 중에서
    골라 쓴다. 못 찾으면 sans-serif로 폴백(한글이 네모(□)로 깨질 수 있음)."""
    import matplotlib.font_manager as fm

    candidates = [
        "Noto Sans CJK KR", "Noto Sans KR", "Noto Sans CJK JP", "Noto Sans CJK SC",
        "NanumGothic", "Malgun Gothic", "AppleGothic",
    ]
    available = {f.name for f in fm.fontManager.ttflist}
    for name in candidates:
        if name in available:
            return name
    return "sans-serif"


plt.rcParams["font.family"] = [_pick_korean_font(), "sans-serif"]
plt.rcParams["axes.unicode_minus"] = False


def make_score_bar_chart(score_counts: dict, output_path: str, title: str = "문항① 점수 분포"):
    scores = list(range(10, 0, -1))
    counts = [int(score_counts.get(s, 0)) for s in scores]

    fig, ax = plt.subplots(figsize=(7, 3.5), dpi=150)
    bars = ax.bar([str(s) for s in scores], counts, color="#4C6EF5")
    for b, c in zip(bars, counts):
        if c > 0:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.05, str(c), ha="center", va="bottom", fontsize=9)
    ax.set_xlabel("점수")
    ax.set_ylabel("응답 인원(명)")
    ax.set_title(title)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    fig.savefig(output_path, transparent=True)
    plt.close(fig)


def make_nps_donut_chart(promoter: int, passive: int, detractor: int, output_path: str, title: str = "NPS 등급 구성"):
    values = [promoter, passive, detractor]
    labels = ["Promoter", "Passive", "Detractor"]
    colors = ["#2F9E44", "#F5A623", "#E03131"]

    # 값이 전부 0인 극단 케이스 방어
    if sum(values) == 0:
        values = [1, 0, 0]

    fig, ax = plt.subplots(figsize=(5, 5), dpi=150)
    wedges, _ = ax.pie(values, colors=colors, startangle=90, wedgeprops=dict(width=0.4))
    total = promoter + passive + detractor
    for w, v, lbl in zip(wedges, [promoter, passive, detractor], labels):
        if v == 0:
            continue
        ang = (w.theta2 + w.theta1) / 2
        import math
        x = 0.8 * math.cos(math.radians(ang))
        y = 0.8 * math.sin(math.radians(ang))
        pct = v / total * 100 if total else 0
        ax.text(x, y, f"{lbl}\n{v}명 ({pct:.0f}%)", ha="center", va="center", fontsize=9)
    ax.set_title(title)
    fig.tight_layout()
    fig.savefig(output_path, transparent=True)
    plt.close(fig)


if __name__ == "__main__":
    import json
    import sys

    with open(sys.argv[1], encoding="utf-8") as f:
        payload = json.load(f)
    make_score_bar_chart(payload["score_counts"], payload["bar_output_path"])
    make_nps_donut_chart(payload["promoter"], payload["passive"], payload["detractor"], payload["donut_output_path"])
    print(json.dumps({"ok": True}))
