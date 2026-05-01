# Slides Extractor

Slides Extractor is a small OpenCV utility for turning lecture recordings into clean slide images, a PowerPoint deck, and an optional PDF.

The cleaned-up version in this repo keeps the original idea of the project, but trims away the prototype scripts and organizes the workflow around one maintainable entry point.

## What it does

- Samples frames from a video at a fixed interval
- Detects meaningful slide changes using frame-difference scoring
- Trims obvious borders around the captured slide region
- Removes near-duplicate frames with perceptual hashing
- Exports the final slide set as:
  - PNG images
  - `.pptx`
  - `.pdf`

## Requirements

- Python 3.10+
- OpenCV
- NumPy
- Pillow
- python-pptx
- img2pdf

Install dependencies with:

```bash
pip install -r requirements.txt
```

## Usage

Run the extractor from the command line:

```bash
python slide_extractor.py --video "path/to/lecture.mp4" --output output
```

Common options:

- `--sample-interval 2.0`: how often to sample the video, in seconds
- `--change-threshold 15.0`: how much a frame must change before it is saved
- `--min-slide-gap 2.5`: minimum time between saved slides
- `--no-pdf`: skip PDF export
- `--no-pptx`: skip PowerPoint export
- `--verbose`: print debug logging

Example:

```bash
python slide_extractor.py --video ".\lecture.mp4" --output ".\output" --sample-interval 2 --change-threshold 14 --verbose
```

## Output

The script creates a folder named after the video file inside the output directory.

Example:

```text
output/
  lecture/
    lecture.pptx
    lecture.pdf
    slides/
      slide_001.png
      slide_002.png
      slide_003.png
```

## How it works

1. The video is sampled every few seconds instead of processing every frame.
2. Each candidate frame is compared with the last saved slide.
3. Frames that do not change enough, or look too similar to an already saved slide, are skipped.
4. The kept frames are written to disk and exported into presentation-friendly formats.

## Notes

- The repo now focuses on the polished extractor rather than the early prototype variants.
- The extracted slides are written into a dedicated folder under the output directory, so it is easy to inspect or reuse them separately.

## License

No license was included in the original project, so none is declared here.
