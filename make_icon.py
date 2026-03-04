# -*- coding: utf-8 -*-
"""
등기부 명부 엔진 — 프로그램 아이콘(app.ico) 생성

- app.ico: exe와 창에 표시되는 아이콘 이미지 파일입니다.
- Pillow 설치 후 이 스크립트를 실행하면 프로젝트 폴더에 app.ico가 생성됩니다.
- build_gui_exe.bat 실행 시 app.ico가 있으면 exe에 자동 적용됩니다.
"""
import os

try:
    from PIL import Image, ImageDraw
except ImportError:
    print("Pillow 없음. pip install Pillow 후 다시 실행하세요.")
    raise SystemExit(1)

OUT = os.path.join(os.path.dirname(__file__), "app.ico")
# Windows에서 탐색기/작업표시줄에 잘 보이도록 여러 크기 포함
SIZES = [256, 64, 48, 32, 16]


def draw_icon(size: int):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    margin = max(2, size // 12)
    r = max(3, size // 6)
    # 배경: 진한 청록색 사각형 (눈에 띄게)
    d.rounded_rectangle(
        [margin, margin, size - margin, size - margin],
        radius=r,
        fill=(6, 95, 70),   # emerald-800
        outline=(5, 46, 22),
        width=max(1, size // 24),
    )
    # 문서/표: 흰색 가로선 (명확하게)
    left = size // 5
    right = size * 4 // 5
    line_w = max(2, size // 16)
    for i in range(1, 5):
        y = size * i // 5
        d.rectangle([left, y - line_w // 2, right, y + line_w // 2], fill=(255, 255, 255))
    # 왼쪽 세로선 (표 느낌)
    d.rectangle([left - line_w // 2, margin, left + line_w // 2, size - margin], fill=(255, 255, 255))
    return img


def main():
    images = [draw_icon(s) for s in SIZES]
    # ICO: 첫 이미지가 대표, 나머지를 append (크기 순서 유지)
    images[0].save(
        OUT,
        format="ICO",
        sizes=[(s, s) for s in SIZES],
        append_images=images[1:],
    )
    print("생성됨:", OUT)


if __name__ == "__main__":
    main()
