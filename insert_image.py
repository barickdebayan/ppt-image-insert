"""
Sequential Gemini image generator and non-destructive slide inserter for .pptx decks.

Usage:
    python insert_image.py <source_pptx> <gemini_api_key> [start_slide_no]

Example:
    python insert_image.py KNM_Wonen.pptx abcxyz 21
"""

from __future__ import annotations

import io
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from google import genai
from google.genai import types
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.util import Emu

# ---------------------------------------------------------------------------
# Configurable settings (no API keys or deck filenames hardcoded)
# ---------------------------------------------------------------------------
IMAGE_MODEL = "gemini-2.5-flash-image"
ASPECT_RATIO = "4:3"
PACING_DELAY_SEC = 2.0
MAX_TRANSIENT_RETRIES = 3
INITIAL_BACKOFF_SEC = 2.0

IMAGE_PROMPT_RE = re.compile(r"Image\s*Prompt\s*:\s*(.*)", re.IGNORECASE | re.DOTALL)
VRAAG_RE = re.compile(r"\bVraag\s+(\d+)\b", re.IGNORECASE)


class QuotaExhaustedError(Exception):
    """Raised when Gemini API returns HTTP 429 or RESOURCE_EXHAUSTED."""


@dataclass
class SlideTarget:
    slide_index_1based: int
    prompt_shape_index: int
    left: int
    top: int
    width: int
    height: int


@dataclass
class QuestionPair:
    vraag_num: Optional[int]
    label: str
    prompt_text: str
    cache_path: Path
    targets: list[SlideTarget] = field(default_factory=list)

    @property
    def start_slide(self) -> int:
        return min(t.slide_index_1based for t in self.targets)

    @property
    def end_slide(self) -> int:
        return max(t.slide_index_1based for t in self.targets)


def parse_cli_args(argv: list[str]) -> tuple[str, Path, str, int]:
    script_name = Path(argv[0]).name if argv else "insert_image.py"
    if len(argv) not in (3, 4):
        print(
            f"Usage: python {script_name} <source_pptx> <gemini_api_key> [start_slide_no]",
            file=sys.stderr,
        )
        sys.exit(2)

    source_pptx = Path(argv[1])
    api_key = argv[2].strip()
    if not api_key:
        print("Error: gemini_api_key must not be empty.", file=sys.stderr)
        sys.exit(2)

    start_slide_no = 1
    if len(argv) == 4:
        try:
            start_slide_no = int(argv[3])
            if start_slide_no < 1:
                raise ValueError("start_slide_no must be >= 1")
        except ValueError as exc:
            print(f"Error: invalid start_slide_no '{argv[3]}': {exc}", file=sys.stderr)
            sys.exit(2)

    return script_name, source_pptx, api_key, start_slide_no


def extract_prompt_from_text(text: str) -> Optional[str]:
    match = IMAGE_PROMPT_RE.search(text)
    if not match:
        return None
    cleaned = " ".join(match.group(1).strip().split())
    return cleaned if cleaned else None


def find_slide_prompt_target(slide, slide_idx_1based: int) -> Optional[tuple[str, SlideTarget]]:
    """Return (prompt_text, SlideTarget) for the first shape containing 'Image Prompt:'."""
    for shape_idx, shape in enumerate(slide.shapes):
        if shape.has_text_frame:
            prompt = extract_prompt_from_text(shape.text_frame.text)
            if prompt:
                return prompt, SlideTarget(
                    slide_index_1based=slide_idx_1based,
                    prompt_shape_index=shape_idx,
                    left=int(shape.left),
                    top=int(shape.top),
                    width=int(shape.width),
                    height=int(shape.height),
                )
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    prompt = extract_prompt_from_text(cell.text)
                    if prompt:
                        return prompt, SlideTarget(
                            slide_index_1based=slide_idx_1based,
                            prompt_shape_index=shape_idx,
                            left=int(shape.left),
                            top=int(shape.top),
                            width=int(shape.width),
                            height=int(shape.height),
                        )
    return None


def detect_vraag_number(slide) -> Optional[int]:
    for shape in slide.shapes:
        if shape.has_text_frame:
            match = VRAAG_RE.search(shape.text_frame.text)
            if match:
                return int(match.group(1))
    return None


def scan_question_pairs(prs: Presentation, cache_dir: Path) -> list[QuestionPair]:
    """
    Scan slides in order and group consecutive slides sharing the same 'Image Prompt:'
    (up to two consecutive slides per question pair: e.g., question + antwoord/uitleg).
    """
    pairs: list[QuestionPair] = []
    auto_seq = 0
    current_pair: Optional[QuestionPair] = None

    for idx_0, slide in enumerate(prs.slides):
        slide_no = idx_0 + 1
        found = find_slide_prompt_target(slide, slide_no)
        vraag_num = detect_vraag_number(slide)

        if found is None:
            current_pair = None
            continue

        prompt_text, target = found

        # Group with previous slide only if consecutive and sharing the exact same Image Prompt:
        can_join_previous = (
            current_pair is not None
            and len(current_pair.targets) < 2
            and current_pair.end_slide == slide_no - 1
            and current_pair.prompt_text == prompt_text
            and (vraag_num is None or current_pair.vraag_num is None or vraag_num == current_pair.vraag_num)
        )

        if can_join_previous:
            current_pair.targets.append(target)
        else:
            auto_seq += 1
            num = vraag_num if vraag_num is not None else auto_seq
            filename = f"vraag_{num:03d}.png"
            label = f"Vraag {num}" if vraag_num is not None else f"Item {auto_seq}"
            current_pair = QuestionPair(
                vraag_num=num,
                label=label,
                prompt_text=prompt_text,
                cache_path=cache_dir / filename,
                targets=[target],
            )
            pairs.append(current_pair)

    return pairs


def is_valid_cached_image(path: Path) -> bool:
    if not path.is_file() or path.stat().st_size == 0:
        return False
    try:
        with Image.open(path) as img:
            img.verify()
        return True
    except Exception:
        return False


def is_quota_error(exc: Exception) -> bool:
    msg = str(exc).upper()
    return "429" in msg or "RESOURCE_EXHAUSTED" in msg or "QUOTA" in msg


def is_transient_error(exc: Exception) -> bool:
    msg = str(exc).upper()
    return any(
        token in msg
        for token in ("500", "502", "503", "504", "UNAVAILABLE", "DEADLINE", "TIMEOUT", "CONNECTION")
    )


def generate_image_once(client: genai.Client, prompt: str, out_path: Path) -> None:
    """Call Gemini image generation with exponential backoff on transient errors."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    backoff = INITIAL_BACKOFF_SEC

    for attempt in range(1, MAX_TRANSIENT_RETRIES + 1):
        try:
            response = client.models.generate_content(
                model=IMAGE_MODEL,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_modalities=["IMAGE"],
                    image_config=types.ImageConfig(aspect_ratio=ASPECT_RATIO),
                ),
            )

            image_bytes: Optional[bytes] = None
            parts = getattr(response, "parts", None) or []
            if not parts and getattr(response, "candidates", None):
                content = getattr(response.candidates[0], "content", None)
                parts = getattr(content, "parts", None) or []

            for part in parts:
                inline = getattr(part, "inline_data", None)
                if inline and getattr(inline, "data", None):
                    image_bytes = inline.data
                    break

            if not image_bytes:
                raise RuntimeError("Gemini response contained no inline image data.")

            with Image.open(io.BytesIO(image_bytes)) as pil_img:
                normalized = ImageOps.exif_transpose(pil_img).convert("RGB")
                temp_path = out_path.with_suffix(".tmp.png")
                normalized.save(temp_path, format="PNG")
                os.replace(temp_path, out_path)

            if not is_valid_cached_image(out_path):
                raise RuntimeError(f"Saved image failed verification: {out_path}")
            return

        except Exception as exc:
            if is_quota_error(exc):
                raise QuotaExhaustedError(str(exc)) from exc
            if is_transient_error(exc) and attempt < MAX_TRANSIENT_RETRIES:
                print(
                    f"  [retry {attempt}/{MAX_TRANSIENT_RETRIES}] Transient error: {exc} "
                    f"(sleeping {backoff:.1f}s)"
                )
                time.sleep(backoff)
                backoff *= 2
                continue
            raise


def compute_fitted_box(
    img_path: Path, box_left: int, box_top: int, box_width: int, box_height: int
) -> tuple[int, int, int, int]:
    """Fit image inside target bounding box while preserving its aspect ratio (no distortion)."""
    with Image.open(img_path) as im:
        img_w, img_h = im.size

    if img_w <= 0 or img_h <= 0 or box_width <= 0 or box_height <= 0:
        return box_left, box_top, box_width, box_height

    img_ratio = img_w / img_h
    box_ratio = box_width / box_height

    if img_ratio > box_ratio:
        fitted_w = box_width
        fitted_h = int(round(box_width / img_ratio))
    else:
        fitted_h = box_height
        fitted_w = int(round(box_height * img_ratio))

    offset_x = box_left + (box_width - fitted_w) // 2
    offset_y = box_top + (box_height - fitted_h) // 2
    return offset_x, offset_y, fitted_w, fitted_h


def remove_or_clear_prompt_shape(slide, shape_idx: int) -> None:
    """Remove the prompt shape cleanly from the slide XML tree without touching other shapes."""
    if shape_idx < 0 or shape_idx >= len(slide.shapes):
        return
    shape = slide.shapes[shape_idx]
    sp_element = shape._element
    parent = sp_element.getparent()
    if parent is not None:
        parent.remove(sp_element)
    elif shape.has_text_frame:
        shape.text_frame.clear()


def insert_image_into_slide(slide, img_path: Path, target: SlideTarget) -> None:
    """Insert image inside target bounds preserving aspect ratio and z-order, then remove prompt shape."""
    x, y, w, h = compute_fitted_box(
        img_path, target.left, target.top, target.width, target.height
    )
    pic = slide.shapes.add_picture(str(img_path), Emu(x), Emu(y), width=Emu(w), height=Emu(h))

    # Move newly added picture element to the original prompt shape's z-order slot
    sp_tree = slide.shapes._spTree
    pic_el = pic._element
    sp_tree.remove(pic_el)
    insert_pos = min(max(target.prompt_shape_index, 0), len(sp_tree))
    sp_tree.insert(insert_pos, pic_el)

    # Re-locate prompt shape by index after inserting picture (index shifts by +1 if inserted before it)
    adjusted_prompt_idx = (
        target.prompt_shape_index + 1
        if insert_pos <= target.prompt_shape_index
        else target.prompt_shape_index
    )
    remove_or_clear_prompt_shape(slide, adjusted_prompt_idx)


def save_presentation_safely(prs: Presentation, output_path: Path) -> None:
    temp_path = output_path.with_name(f".{output_path.stem}.tmp.pptx")
    prs.save(str(temp_path))
    os.replace(temp_path, output_path)


def select_starting_pairs(pairs: list[QuestionPair], start_slide_no: int) -> list[QuestionPair]:
    """Start at the question pair containing or starting at start_slide_no."""
    selected: list[QuestionPair] = []
    for pair in pairs:
        if pair.end_slide >= start_slide_no:
            selected.append(pair)
    return selected


def print_resume_command(
    script_name: str, source_pptx: Path, next_slide_no: int
) -> None:
    print(f"Resume with: python {script_name} {source_pptx} <NEW_GEMINI_API_KEY> {next_slide_no}")


def main() -> None:
    script_name, source_pptx, api_key, start_slide_no = parse_cli_args(sys.argv)

    if not source_pptx.is_file():
        print(f"Error: source presentation not found: {source_pptx}", file=sys.stderr)
        sys.exit(1)

    deck_stem = source_pptx.stem
    output_pptx = Path(f"{deck_stem}_updated.pptx")
    cache_dir = Path(f"generated_images_{deck_stem}")

    working_source = output_pptx if output_pptx.is_file() else source_pptx
    prs = Presentation(str(working_source))

    all_pairs = scan_question_pairs(prs, cache_dir)
    target_pairs = select_starting_pairs(all_pairs, start_slide_no)

    client = genai.Client(api_key=api_key)

    last_updated_slide: Optional[int] = None
    images_generated_this_run = 0
    cached_images_reused = 0
    slides_updated_count = 0
    api_calls_made = 0
    halt_reason: Optional[str] = None
    next_or_failed_slide: Optional[int] = None

    print(
        f"Loaded '{working_source.name}' ({len(prs.slides)} slides). "
        f"Output: '{output_pptx.name}' | Cache: '{cache_dir}/' | Start slide: {start_slide_no}"
    )

    try:
        for pair in target_pairs:
            slide_list_str = ", ".join(str(t.slide_index_1based) for t in pair.targets)
            print(f"\n[{pair.label}] Slides [{slide_list_str}] -> cache '{pair.cache_path.name}'")

            # Step 1: Reuse valid cached image or generate once sequentially
            if is_valid_cached_image(pair.cache_path):
                cached_images_reused += 1
                print(f"  Image status: CACHED ('{pair.cache_path}')")
            else:
                if api_calls_made > 0 and PACING_DELAY_SEC > 0:
                    time.sleep(PACING_DELAY_SEC)
                try:
                    generate_image_once(client, pair.prompt_text, pair.cache_path)
                except QuotaExhaustedError as q_err:
                    halt_reason = f"Quota / rate-limit reached: {q_err}"
                    next_or_failed_slide = pair.start_slide
                    raise
                api_calls_made += 1
                images_generated_this_run += 1
                print(f"  Image status: GENERATED ('{pair.cache_path}')")

            # Step 2: Insert same generated/cached image onto each target slide (question + antwoord/uitleg)
            inserted_slides: list[int] = []
            for target in pair.targets:
                slide_obj = prs.slides[target.slide_index_1based - 1]
                insert_image_into_slide(slide_obj, pair.cache_path, target)
                inserted_slides.append(target.slide_index_1based)
                last_updated_slide = target.slide_index_1based
                slides_updated_count += 1

            # Step 3: Checkpoint deck only after both image and slide insertion succeed
            save_presentation_safely(prs, output_pptx)
            print(f"  Inserted into slides: {inserted_slides} (saved -> '{output_pptx.name}')")

    except QuotaExhaustedError:
        save_presentation_safely(prs, output_pptx)
        print(f"\n[HALTED] {halt_reason}")
        print(f"Last slide updated in this run: {last_updated_slide}")
        if next_or_failed_slide is not None:
            print_resume_command(script_name, source_pptx, next_or_failed_slide)

    except Exception as exc:
        save_presentation_safely(prs, output_pptx)
        halt_reason = f"Fatal error: {exc}"
        print(f"\n[HALTED] {halt_reason}", file=sys.stderr)
        print(f"Last slide updated in this run: {last_updated_slide}")
        resume_slide = last_updated_slide + 1 if last_updated_slide is not None else start_slide_no
        print_resume_command(script_name, source_pptx, resume_slide)

    # Final summary
    processed_count = (
        len(target_pairs)
        if halt_reason is None
        else max(
            0,
            next(
                (i for i, p in enumerate(target_pairs) if p.start_slide == next_or_failed_slide),
                0,
            ),
        )
    )
    remaining_pairs = target_pairs[processed_count:]
    remaining_slides = sum(len(p.targets) for p in remaining_pairs)

    print("\n--- Summary ---")
    print(f"Last slide number updated in this run : {last_updated_slide}")
    print(f"Images generated this run           : {images_generated_this_run}")
    print(f"Cached/reused images                : {cached_images_reused}")
    print(f"Slides updated this run             : {slides_updated_count}")
    print(f"Remaining unprocessed questions     : {len(remaining_pairs)}")
    print(f"Remaining unprocessed target slides : {remaining_slides}")


if __name__ == "__main__":
    main()
