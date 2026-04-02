import argparse
import math
from pathlib import Path

try:
    from PIL import Image, ImageChops, ImageStat
except ImportError as exc:
    raise SystemExit(
        "compare-renders.py requires Pillow. Install with: pip install pillow"
    ) from exc


def rms_diff(img_a: Image.Image, img_b: Image.Image) -> float:
    if img_a.size != img_b.size:
        img_b = img_b.resize(img_a.size)
    diff = ImageChops.difference(img_a, img_b)
    stat = ImageStat.Stat(diff)
    channels = stat.rms or [0.0]
    return math.sqrt(sum(channel * channel for channel in channels) / len(channels))


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("source_dir")
    parser.add_argument("sample_dir")
    args = parser.parse_args()

    source_dir = Path(args.source_dir)
    sample_dir = Path(args.sample_dir)
    source_files = sorted(source_dir.glob("slide-*.png"))
    sample_files = sorted(sample_dir.glob("slide-*.png"))

    sample_map = {path.name: path for path in sample_files}
    scores = []

    for src in source_files:
        if src.name not in sample_map:
            print(f"{src.name}: missing in sample output")
            continue
        with Image.open(src) as image_a, Image.open(sample_map[src.name]) as image_b:
            score = rms_diff(image_a.convert("RGB"), image_b.convert("RGB"))
            scores.append(score)
            print(f"{src.name}: RMS={score:.2f}")

    if not scores:
        raise SystemExit("No comparable slide PNGs found.")

    avg = sum(scores) / len(scores)
    print(f"Compared {len(scores)} slides. Average RMS={avg:.2f}")


if __name__ == "__main__":
    main()
