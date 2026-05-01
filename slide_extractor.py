"""Slide extraction from lecture recordings.

This script samples frames from a video, keeps frames that differ enough from the
last saved slide, trims obvious borders, and exports the results as PNG images,
PPTX, and optionally a PDF.
"""

from __future__ import annotations

import argparse
import logging
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import NamedTuple, Sequence

import cv2
import img2pdf
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.util import Inches


LOGGER = logging.getLogger("slide_extractor")


class SampledFrame(NamedTuple):
    timestamp_seconds: float
    frame: np.ndarray


@dataclass(frozen=True)
class ExtractionConfig:
    sample_interval_seconds: float = 2.0
    change_threshold: float = 15.0
    min_slide_gap_seconds: float = 2.5
    max_slides: int | None = None
    dedupe_distance: int = 6
    border_threshold: int = 12
    export_pdf: bool = True
    export_pptx: bool = True


@dataclass(frozen=True)
class ExtractionResult:
    output_dir: Path
    slide_paths: list[Path]
    pptx_path: Path | None
    pdf_path: Path | None


def probe_video(video_path: Path) -> tuple[float, int, float]:
    capture = cv2.VideoCapture(str(video_path))
    if not capture.isOpened():
        raise ValueError(f"Could not open video file: {video_path}")

    try:
        fps = float(capture.get(cv2.CAP_PROP_FPS))
        frame_count = int(capture.get(cv2.CAP_PROP_FRAME_COUNT))
        duration_seconds = (frame_count / fps) if fps > 0 else 0.0
        if fps <= 0 or duration_seconds <= 0:
            raise ValueError("Video metadata is invalid or missing frame rate information.")
        return fps, frame_count, duration_seconds
    finally:
        capture.release()


def sample_frames(video_path: Path, sample_interval_seconds: float) -> list[SampledFrame]:
    if sample_interval_seconds <= 0:
        raise ValueError("sample_interval_seconds must be greater than zero.")

    _, _, duration_seconds = probe_video(video_path)
    capture = cv2.VideoCapture(str(video_path))
    if not capture.isOpened():
        raise ValueError(f"Could not open video file: {video_path}")

    samples: list[SampledFrame] = []
    try:
        timestamp = 0.0
        while timestamp <= duration_seconds + 1e-6:
            capture.set(cv2.CAP_PROP_POS_MSEC, timestamp * 1000.0)
            success, frame = capture.read()
            if success:
                samples.append(SampledFrame(timestamp, frame))
            timestamp += sample_interval_seconds
    finally:
        capture.release()

    return samples


def frame_change_score(previous: np.ndarray, current: np.ndarray) -> float:
    previous_gray = cv2.cvtColor(previous, cv2.COLOR_BGR2GRAY)
    current_gray = cv2.cvtColor(current, cv2.COLOR_BGR2GRAY)
    previous_gray = cv2.GaussianBlur(previous_gray, (5, 5), 0)
    current_gray = cv2.GaussianBlur(current_gray, (5, 5), 0)
    diff = cv2.absdiff(previous_gray, current_gray)
    return float(diff.mean())


def average_hash(frame: np.ndarray, hash_size: int = 8) -> np.ndarray:
    rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
    resampling = getattr(getattr(Image, "Resampling", Image), "LANCZOS")
    image = Image.fromarray(rgb).convert("L").resize((hash_size + 1, hash_size), resampling)
    pixels = np.asarray(image, dtype=np.uint8)
    return pixels[:, 1:] > pixels[:, :-1]


def hash_distance(left: np.ndarray, right: np.ndarray) -> int:
    return int(np.count_nonzero(left != right))


def trim_to_content(frame: np.ndarray, threshold: int = 12, padding: int = 8) -> np.ndarray:
    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
    mask = gray > threshold
    if not np.any(mask):
        return frame

    y_indices, x_indices = np.where(mask)
    top = max(int(y_indices.min()) - padding, 0)
    bottom = min(int(y_indices.max()) + padding + 1, frame.shape[0])
    left = max(int(x_indices.min()) - padding, 0)
    right = min(int(x_indices.max()) + padding + 1, frame.shape[1])

    if bottom <= top or right <= left:
        return frame
    return frame[top:bottom, left:right]


def prepare_output_directory(output_root: Path, video_path: Path) -> Path:
    output_dir = output_root / video_path.stem
    if output_dir.exists():
        shutil.rmtree(output_dir)
    (output_dir / "slides").mkdir(parents=True, exist_ok=True)
    return output_dir


def save_slide_image(frame: np.ndarray, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    if not cv2.imwrite(str(destination), frame):
        raise RuntimeError(f"Failed to write slide image: {destination}")


def export_to_pptx(slide_paths: Sequence[Path], destination: Path) -> None:
    presentation = Presentation()
    for slide_path in slide_paths:
        slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        slide.shapes.add_picture(str(slide_path), Inches(0.5), Inches(0.5), width=Inches(9))
    presentation.save(str(destination))


def export_to_pdf(slide_paths: Sequence[Path], destination: Path) -> None:
    with destination.open("wb") as file_handle:
        file_handle.write(img2pdf.convert([str(path) for path in slide_paths]))


def extract_slides(video_path: Path, output_root: Path, config: ExtractionConfig) -> ExtractionResult:
    samples = sample_frames(video_path, config.sample_interval_seconds)
    if not samples:
        raise RuntimeError("No frames could be sampled from the video.")

    output_dir = prepare_output_directory(output_root, video_path)
    slides_dir = output_dir / "slides"

    saved_paths: list[Path] = []
    saved_hashes: list[np.ndarray] = []
    last_saved_timestamp = float("-inf")
    last_saved_frame: np.ndarray | None = None

    for index, sample in enumerate(samples):
        frame = trim_to_content(sample.frame, threshold=config.border_threshold)

        if last_saved_frame is None:
            slide_path = slides_dir / f"slide_{len(saved_paths) + 1:03}.png"
            save_slide_image(frame, slide_path)
            saved_paths.append(slide_path)
            saved_hashes.append(average_hash(frame))
            last_saved_frame = sample.frame
            last_saved_timestamp = sample.timestamp_seconds
            continue

        score = frame_change_score(last_saved_frame, sample.frame)
        if score < config.change_threshold:
            continue

        if sample.timestamp_seconds - last_saved_timestamp < config.min_slide_gap_seconds:
            continue

        current_hash = average_hash(frame)
        if any(hash_distance(current_hash, saved_hash) <= config.dedupe_distance for saved_hash in saved_hashes):
            continue

        slide_path = slides_dir / f"slide_{len(saved_paths) + 1:03}.png"
        save_slide_image(frame, slide_path)
        saved_paths.append(slide_path)
        saved_hashes.append(current_hash)
        last_saved_frame = sample.frame
        last_saved_timestamp = sample.timestamp_seconds

        if config.max_slides is not None and len(saved_paths) >= config.max_slides:
            break

        LOGGER.debug("Kept sample %s at %.2fs", index, sample.timestamp_seconds)

    pptx_path = output_dir / f"{video_path.stem}.pptx" if config.export_pptx else None
    pdf_path = output_dir / f"{video_path.stem}.pdf" if config.export_pdf else None

    if config.export_pptx and saved_paths and pptx_path is not None:
        export_to_pptx(saved_paths, pptx_path)
    if config.export_pdf and saved_paths and pdf_path is not None:
        export_to_pdf(saved_paths, pdf_path)

    return ExtractionResult(
        output_dir=output_dir,
        slide_paths=saved_paths,
        pptx_path=pptx_path if config.export_pptx and saved_paths else None,
        pdf_path=pdf_path if config.export_pdf and saved_paths else None,
    )


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Extract clean slide images from a lecture recording and export them to PPTX/PDF."
    )
    parser.add_argument("--video", required=True, help="Path to the input video file.")
    parser.add_argument(
        "--output",
        default="output",
        help="Directory where the extracted slides and exports will be written.",
    )
    parser.add_argument(
        "--sample-interval",
        type=float,
        default=2.0,
        help="Sample one frame every N seconds.",
    )
    parser.add_argument(
        "--change-threshold",
        type=float,
        default=15.0,
        help="Mean pixel difference required to treat a sample as a new slide.",
    )
    parser.add_argument(
        "--min-slide-gap",
        type=float,
        default=2.5,
        help="Minimum number of seconds between saved slides.",
    )
    parser.add_argument(
        "--max-slides",
        type=int,
        default=None,
        help="Optional cap on the number of extracted slides.",
    )
    parser.add_argument("--no-pdf", action="store_true", help="Skip PDF export.")
    parser.add_argument("--no-pptx", action="store_true", help="Skip PowerPoint export.")
    parser.add_argument("--dedupe-distance", type=int, default=6, help="Perceptual hash distance used to skip duplicates.")
    parser.add_argument("--border-threshold", type=int, default=12, help="Brightness threshold used when trimming borders.")
    parser.add_argument("--verbose", action="store_true", help="Enable debug logging.")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s: %(message)s",
    )

    video_path = Path(args.video).expanduser().resolve()
    output_root = Path(args.output).expanduser().resolve()

    if not video_path.exists():
        parser.error(f"Video file does not exist: {video_path}")

    config = ExtractionConfig(
        sample_interval_seconds=args.sample_interval,
        change_threshold=args.change_threshold,
        min_slide_gap_seconds=args.min_slide_gap,
        max_slides=args.max_slides,
        dedupe_distance=args.dedupe_distance,
        border_threshold=args.border_threshold,
        export_pdf=not args.no_pdf,
        export_pptx=not args.no_pptx,
    )

    LOGGER.info("Processing %s", video_path.name)
    result = extract_slides(video_path, output_root, config)

    LOGGER.info("Saved %d slide(s) to %s", len(result.slide_paths), result.output_dir)
    if result.pptx_path is not None:
        LOGGER.info("PowerPoint export: %s", result.pptx_path)
    if result.pdf_path is not None:
        LOGGER.info("PDF export: %s", result.pdf_path)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
