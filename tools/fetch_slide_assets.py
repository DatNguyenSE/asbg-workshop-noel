"""Tải font, icon và ảnh meme về slides/assets để chiếu slide không cần internet."""

import pathlib
import re
import urllib.request

ROOT = pathlib.Path(__file__).resolve().parent.parent / "slides" / "assets"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"

MEMES = {
    "sad-pablo": "https://i.imgflip.com/1c1uej.jpg",
    "leo-cheers": "https://i.imgflip.com/39t1o.jpg",
    "drake": "https://i.imgflip.com/30b1gx.jpg",
    "fry-money": "https://i.imgflip.com/3si4.jpg",
    "harold": "https://i.imgflip.com/gk5el.jpg",
    "pigeon": "https://i.imgflip.com/1o00in.jpg",
    "yelling-cat": "https://i.imgflip.com/345v97.jpg",
    "monkey-puppet": "https://i.imgflip.com/2gnnjh.jpg",
    "roll-safe": "https://i.imgflip.com/1h7in3.jpg",
    "pikachu": "https://i.imgflip.com/2kbn1e.jpg",
}

FONTS_CSS = (
    "https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;700;800"
    "&family=Anton&display=swap"
)
PHOSPHOR = "https://unpkg.com/@phosphor-icons/web@2.1.1/src/bold/"


def get(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read()


def main() -> None:
    memes = ROOT / "memes"
    memes.mkdir(parents=True, exist_ok=True)
    for name, url in MEMES.items():
        data = get(url)
        (memes / f"{name}.jpg").write_bytes(data)
        print(f"meme {name}: {len(data)} bytes")

    fonts = ROOT / "fonts"
    fonts.mkdir(exist_ok=True)
    css = get(FONTS_CSS).decode("utf-8")
    for i, url in enumerate(sorted(set(re.findall(r"url\((https://[^)]+)\)", css)))):
        local = f"f{i}.woff2"
        (fonts / local).write_bytes(get(url))
        css = css.replace(url, local)
    (fonts / "fonts.css").write_text(css, encoding="utf-8")
    print(f"fonts: {len(list(fonts.glob('*.woff2')))} files")

    icons = ROOT / "icons"
    icons.mkdir(exist_ok=True)
    css = get(PHOSPHOR + "style.css").decode("utf-8")
    for ref in sorted(set(re.findall(r"url\(\"?\./([^\")?#]+)", css))):
        (icons / ref).write_bytes(get(PHOSPHOR + ref))
    (icons / "style.css").write_text(css, encoding="utf-8")
    print(f"icons: {sorted(p.name for p in icons.iterdir())}")


if __name__ == "__main__":
    main()
