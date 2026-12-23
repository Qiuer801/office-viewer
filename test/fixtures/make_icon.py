from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ROOT = Path(__file__).resolve().parents[2]
MEDIA = ROOT / "media"
MEDIA.mkdir(exist_ok=True)

S = 4  # supersampling factor
W = H = 256 * S


def font(size: int, bold: bool = True) -> ImageFont.FreeTypeFont:
    name = "segoeuib.ttf" if bold else "segoeui.ttf"
    try:
        return ImageFont.truetype(str(Path("C:/Windows/Fonts") / name), size)
    except OSError:
        return ImageFont.load_default()


def rr(draw: ImageDraw.ImageDraw, box, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def main() -> None:
    image = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)

    # Background tile with a vertical gradient and soft inner highlight.
    rr(draw, (8 * S, 8 * S, 248 * S, 248 * S), 48 * S, "#10233b")
    gradient = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    gd = ImageDraw.Draw(gradient)
    for y in range(8 * S, 248 * S):
        t = (y - 8 * S) / (240 * S)
        color = (
            int(24 + 12 * t),
            int(44 + 24 * t),
            int(74 + 42 * t),
            255,
        )
        gd.line([(8 * S, y), (248 * S, y)], fill=color)
    mask = Image.new("L", (W, H), 0)
    ImageDraw.Draw(mask).rounded_rectangle((8 * S, 8 * S, 248 * S, 248 * S), radius=48 * S, fill=255)
    image.paste(gradient, (0, 0), mask)
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((8 * S, 8 * S, 248 * S, 248 * S), radius=48 * S, outline="#3e5674", width=2 * S)

    # Soft shadow under the cards.
    shadow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    rr(sd, (36 * S, 60 * S, 220 * S, 222 * S), 20 * S, (0, 0, 0, 150))
    shadow = shadow.filter(ImageFilter.GaussianBlur(10 * S))
    image.alpha_composite(shadow)
    draw = ImageDraw.Draw(image)

    # Word card.
    rr(draw, (32 * S, 42 * S, 144 * S, 208 * S), 18 * S, "#2b579a")
    draw.rounded_rectangle((32 * S, 42 * S, 144 * S, 208 * S), radius=18 * S, outline="#4472b0", width=2 * S)
    draw.text((88 * S, 132 * S), "W", font=font(92 * S), fill="#ffffff", anchor="mm")

    # Excel card (overlapping, slightly smaller).
    rr(draw, (112 * S, 68 * S, 228 * S, 202 * S), 18 * S, "#1d6f42")
    draw.rounded_rectangle((112 * S, 68 * S, 228 * S, 202 * S), radius=18 * S, outline="#3b8b5d", width=2 * S)
    draw.text((170 * S, 144 * S), "X", font=font(82 * S), fill="#ffffff", anchor="mm")

    # A small grid accent on the Excel card.
    grid_color = "#b6dfc7"
    for i in range(1, 4):
        x = 130 * S + i * 20 * S
        draw.line((x, 184 * S, x, 190 * S), fill=grid_color, width=2 * S)
    draw.line((130 * S, 187 * S, 190 * S, 187 * S), fill=grid_color, width=2 * S)

    final = image.resize((256, 256), Image.LANCZOS)
    target = MEDIA / "icon.png"
    final.save(target)
    print(f"wrote {target} ({target.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
