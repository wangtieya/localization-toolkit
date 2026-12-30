"""Regenerate the synthetic OCR sample images and workbook."""

from pathlib import Path

from openpyxl import Workbook
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent / "grok_ocr"
FONT_CANDIDATES = [
    Path(r"C:\Windows\Fonts\msyh.ttc"),
    Path(r"C:\Windows\Fonts\arial.ttf"),
    Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
]

SAMPLES = {
    "en": "Start Game",
    "de-DE": "Spiel starten",
    "zh-CN": "开始游戏",
    "pt-BR": "Iniciar jogo",
}


def load_font(size: int):
    for path in FONT_CANDIDATES:
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def write_image(locale: str, text: str) -> None:
    folder = ROOT / locale
    folder.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (640, 240), "#1b1f2a")
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((40, 70, 600, 170), radius=16, fill="#3d7eff")
    font = load_font(42)
    bbox = draw.textbbox((0, 0), text, font=font)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(((640 - tw) / 2, (240 - th) / 2 - 6), text, fill="white", font=font)
    img.save(folder / "1.png")


def write_workbook() -> None:
    wb = Workbook()
    global_ws = wb.active
    global_ws.title = "Global"
    global_ws.append(["Page", "en", "de-DE", "zh-CN"])
    global_ws.append([1, "", "", ""])

    latam = wb.create_sheet("LATAM")
    latam.append(["Page", "pt-BR", "es-LAS"])
    latam.append([1, "", ""])
    wb.save(ROOT / "ocr.xlsx")


def main() -> None:
    ROOT.mkdir(parents=True, exist_ok=True)
    for locale, text in SAMPLES.items():
        write_image(locale, text)
    write_workbook()
    print(f"Wrote samples under {ROOT}")


if __name__ == "__main__":
    main()
