"""
Sequential Cloudflare Workers AI image generator and non-destructive slide inserter for .pptx decks.

Usage:
    python insert_image.py <source_pptx> <cf_account_id> <cf_api_token> [--start-slide N] [--ignore-slides 1,2,...] [--mock]

Optional extra Cloudflare accounts via environment variables (used automatically on daily quota exhaustion):
    CF_ACCOUNT_ID_2 + CF_API_TOKEN_2
    CF_ACCOUNT_ID_3 + CF_API_TOKEN_3
"""

from __future__ import annotations

import base64
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from PIL import Image, ImageDraw, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu

# ---------------------------------------------------------------------------
# Configurable settings
# ---------------------------------------------------------------------------
CF_IMAGE_MODEL = "@cf/black-forest-labs/flux-1-schnell"
IMAGE_WIDTH = 1024
IMAGE_HEIGHT = 768  # Exact 4:3 aspect ratio
FLUX_STEPS = 4  # Optimal for flux-1-schnell (fast & low neuron cost)
PACING_DELAY_SEC = 1.5
MAX_TRANSIENT_RETRIES = 3
INITIAL_BACKOFF_SEC = 2.0

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

IMAGE_PROMPT_RE = re.compile(r"Image\s*Prompt\s*:\s*(.*)", re.IGNORECASE | re.DOTALL)
VRAAG_RE = re.compile(r"\bVraag\s+(\d+)\b", re.IGNORECASE)


class QuotaExhaustedError(Exception):
    """Raised when Cloudflare Workers AI daily neuron/rate limit is reached."""


@dataclass
class SlideTarget:
    slide_index_1based: int
    prompt_shape: object
    top_level_shape_index: int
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


def parse_ignored_slides(raw: str) -> set[int]:
    ignored: set[int] = set()
    for part in raw.split(","):
        part = part.strip()
        if part.isdigit() and int(part) >= 1:
            ignored.add(int(part))
    return ignored


def parse_start_slide_value(raw: str) -> int:
    try:
        slide_no = int(raw.strip())
        if slide_no < 1:
            raise ValueError("start slide must be >= 1")
        return slide_no
    except ValueError as exc:
        print(f"Error: invalid start slide '{raw}': {exc}", file=sys.stderr)
        sys.exit(2)


def parse_cli_args(argv: list[str]) -> tuple[str, Path, str, str, int, bool, set[int]]:
    script_name = Path(argv[0]).name if argv else "insert_image.py"
    mock_mode = False
    ignored_slides: set[int] = set()
    start_slide_no: Optional[int] = None
    positional: list[str] = []

    i = 1
    while i < len(argv):
        arg = argv[i]
        if arg == "--mock":
            mock_mode = True
            i += 1
        elif arg == "--start-slide":
            if i + 1 >= len(argv):
                print("Error: --start-slide requires a 1-based slide number.", file=sys.stderr)
                sys.exit(2)
            start_slide_no = parse_start_slide_value(argv[i + 1])
            i += 2
        elif arg.startswith("--start-slide="):
            start_slide_no = parse_start_slide_value(arg.split("=", 1)[1])
            i += 1
        elif arg == "--ignore-slides":
            if i + 1 >= len(argv):
                print(
                    "Error: --ignore-slides requires a comma-separated list of slide numbers.",
                    file=sys.stderr,
                )
                sys.exit(2)
            ignored_slides.update(parse_ignored_slides(argv[i + 1]))
            i += 2
        elif arg.startswith("--ignore-slides="):
            ignored_slides.update(parse_ignored_slides(arg.split("=", 1)[1]))
            i += 1
        else:
            positional.append(arg)
            i += 1

    if len(positional) != 3:
        print(
            f"Usage: python {script_name} <source_pptx> <cf_account_id> <cf_api_token> "
            f"[--start-slide N] [--ignore-slides 1,2,...] [--mock]",
            file=sys.stderr,
        )
        sys.exit(2)

    source_pptx = Path(positional[0])
    account_id = positional[1].strip()
    api_token = positional[2].strip()
    if (not account_id or not api_token) and not mock_mode:
        print("Error: cf_account_id and cf_api_token must not be empty.", file=sys.stderr)
        sys.exit(2)

    final_start_slide = start_slide_no if start_slide_no is not None else 1
    return (
        script_name,
        source_pptx,
        account_id,
        api_token,
        final_start_slide,
        mock_mode,
        ignored_slides,
    )


def build_cf_credential_pool(
    primary_account_id: str, primary_token: str
) -> list[tuple[str, str, str]]:
    """Build ordered deduplicated list of (label, account_id, api_token) tuples."""
    candidates: list[tuple[str, str, str]] = []
    if primary_account_id.strip() and primary_token.strip():
        candidates.append(
            ("Primary Cloudflare account", primary_account_id.strip(), primary_token.strip())
        )

    for acct_env, tok_env, label in (
        ("CF_ACCOUNT_ID", "CF_API_TOKEN", "CF_ACCOUNT_ID"),
        ("CF_ACCOUNT_ID_2", "CF_API_TOKEN_2", "CF_ACCOUNT_ID_2"),
        ("CF_ACCOUNT_ID_3", "CF_API_TOKEN_3", "CF_ACCOUNT_ID_3"),
    ):
        acct = os.environ.get(acct_env, "").strip()
        tok = os.environ.get(tok_env, "").strip()
        if acct and tok:
            candidates.append((label, acct, tok))

    pool: list[tuple[str, str, str]] = []
    seen: set[tuple[str, str]] = set()
    for label, acct, tok in candidates:
        if (acct, tok) not in seen:
            seen.add((acct, tok))
            pool.append((label, acct, tok))
    return pool


def get_group_transform(group_shape) -> tuple[int, int, int, int, float, float]:
    """Return (grp_left, grp_top, ch_left, ch_top, scale_x, scale_y) in EMUs."""
    grp_sp_pr = getattr(group_shape._element, "grpSpPr", None)
    off = grp_sp_pr.find(f"{{{NS_A}}}xfrm/{{{NS_A}}}off") if grp_sp_pr is not None else None
    ext = grp_sp_pr.find(f"{{{NS_A}}}xfrm/{{{NS_A}}}ext") if grp_sp_pr is not None else None
    ch_off = grp_sp_pr.find(f"{{{NS_A}}}xfrm/{{{NS_A}}}chOff") if grp_sp_pr is not None else None
    ch_ext = grp_sp_pr.find(f"{{{NS_A}}}xfrm/{{{NS_A}}}chExt") if grp_sp_pr is not None else None

    grp_left = (
        int(off.get("x"))
        if off is not None and off.get("x") is not None
        else int(group_shape.left)
    )
    grp_top = (
        int(off.get("y"))
        if off is not None and off.get("y") is not None
        else int(group_shape.top)
    )
    grp_w = (
        int(ext.get("cx"))
        if ext is not None and ext.get("cx") is not None
        else int(group_shape.width)
    )
    grp_h = (
        int(ext.get("cy"))
        if ext is not None and ext.get("cy") is not None
        else int(group_shape.height)
    )

    ch_left = (
        int(ch_off.get("x"))
        if ch_off is not None and ch_off.get("x") is not None
        else grp_left
    )
    ch_top = (
        int(ch_off.get("y"))
        if ch_off is not None and ch_off.get("y") is not None
        else grp_top
    )
    ch_w = (
        int(ch_ext.get("cx"))
        if ch_ext is not None and ch_ext.get("cx") is not None
        else grp_w
    )
    ch_h = (
        int(ch_ext.get("cy"))
        if ch_ext is not None and ch_ext.get("cy") is not None
        else grp_h
    )

    scale_x = (grp_w / ch_w) if ch_w else 1.0
    scale_y = (grp_h / ch_h) if ch_h else 1.0
    return grp_left, grp_top, ch_left, ch_top, scale_x, scale_y


def iter_group_children(
    group_shape,
    grp_left: int,
    grp_top: int,
    ch_left: int,
    ch_top: int,
    scale_x: float,
    scale_y: float,
):
    """Yield (child_shape, left, top, width, height) in slide-level EMUs."""
    for child in group_shape.shapes:
        c_left = int(round(grp_left + (int(child.left) - ch_left) * scale_x))
        c_top = int(round(grp_top + (int(child.top) - ch_top) * scale_y))
        c_w = int(round(int(child.width) * scale_x))
        c_h = int(round(int(child.height) * scale_y))

        if child.shape_type == MSO_SHAPE_TYPE.GROUP:
            n_gl, n_gt, n_cl, n_ct, n_sx, n_sy = get_group_transform(child)
            mapped_gl = int(round(grp_left + (n_gl - ch_left) * scale_x))
            mapped_gt = int(round(grp_top + (n_gt - ch_top) * scale_y))
            yield from iter_group_children(
                child,
                mapped_gl,
                mapped_gt,
                n_cl,
                n_ct,
                scale_x * n_sx,
                scale_y * n_sy,
            )
        else:
            yield child, c_left, c_top, c_w, c_h


def iter_all_shapes(shapes):
    """Yield (shape, top_level_shape_index, left, top, width, height) in slide-level EMUs."""
    for top_idx, shape in enumerate(shapes):
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            gl, gt, cl, ct, sx, sy = get_group_transform(shape)
            for child, l, t, w, h in iter_group_children(shape, gl, gt, cl, ct, sx, sy):
                yield child, top_idx, l, t, w, h
        else:
            yield (
                shape,
                top_idx,
                int(shape.left),
                int(shape.top),
                int(shape.width),
                int(shape.height),
            )


def extract_prompt_from_text(text: str) -> Optional[str]:
    match = IMAGE_PROMPT_RE.search(text)
    if not match:
        return None
    cleaned = " ".join(match.group(1).strip().split())
    return cleaned if cleaned else None


def find_slide_prompt_target(slide, slide_idx_1based: int) -> Optional[tuple[str, SlideTarget]]:
    """Return (prompt_text, SlideTarget) for the first shape (including grouped) with 'Image Prompt:'."""
    for shape, top_idx, left, top, width, height in iter_all_shapes(slide.shapes):
        if shape.has_text_frame:
            prompt = extract_prompt_from_text(shape.text_frame.text)
            if prompt:
                return prompt, SlideTarget(
                    slide_index_1based=slide_idx_1based,
                    prompt_shape=shape,
                    top_level_shape_index=top_idx,
                    left=left,
                    top=top,
                    width=width,
                    height=height,
                )
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    prompt = extract_prompt_from_text(cell.text)
                    if prompt:
                        return prompt, SlideTarget(
                            slide_index_1based=slide_idx_1based,
                            prompt_shape=shape,
                            top_level_shape_index=top_idx,
                            left=left,
                            top=top,
                            width=width,
                            height=height,
                        )
    return None


def detect_vraag_number(slide) -> Optional[int]:
    for shape, _, _, _, _, _ in iter_all_shapes(slide.shapes):
        if shape.has_text_frame:
            match = VRAAG_RE.search(shape.text_frame.text)
            if match:
                return int(match.group(1))
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    match = VRAAG_RE.search(cell.text)
                    if match:
                        return int(match.group(1))
    return None


def scan_question_pairs(
    prs: Presentation, cache_dir: Path, ignored_slides: Optional[set[int]] = None
) -> list[QuestionPair]:
    """
    Scan slides sequentially, skipping non-question/text slides (such as title or text/divider
    slides without an 'Image Prompt:', or any slide numbers passed via --ignore-slides).
    Any non-question or skipped slide breaks pairing so slides on either side are never merged.
    Pairs up to two consecutive slides sharing the same 'Image Prompt:'.
    """
    ignored_set = ignored_slides or set()
    pairs: list[QuestionPair] = []
    auto_seq = 0
    current_pair: Optional[QuestionPair] = None

    for idx_0, slide in enumerate(prs.slides):
        slide_no = idx_0 + 1

        if slide_no in ignored_set:
            current_pair = None
            continue

        found = find_slide_prompt_target(slide, slide_no)
        if found is None:
            current_pair = None
            continue

        prompt_text, target = found
        vraag_num = detect_vraag_number(slide)

        can_join_previous = (
            current_pair is not None
            and len(current_pair.targets) < 2
            and current_pair.end_slide == slide_no - 1
            and current_pair.prompt_text == prompt_text
            and (
                vraag_num is None
                or current_pair.vraag_num is None
                or vraag_num == current_pair.vraag_num
            )
        )

        if can_join_previous:
            if current_pair.vraag_num is None and vraag_num is not None:
                current_pair.vraag_num = vraag_num
                current_pair.label = f"Vraag {vraag_num}"
                current_pair.cache_path = cache_dir / f"vraag_{vraag_num:03d}.png"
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


def is_quota_error(status_code: Optional[int], message: str) -> bool:
    msg = message.upper()
    if status_code == 429:
        return True
    return any(
        token in msg
        for token in (
            "NEURON",
            "QUOTA",
            "DAILY",
            "RATE LIMIT",
            "TOO MANY REQUESTS",
            "LIMIT EXCEEDED",
            "10000",
        )
    )


def is_transient_error(status_code: Optional[int], message: str) -> bool:
    if status_code in (500, 502, 503, 504):
        return True
    msg = message.upper()
    return any(
        token in msg
        for token in ("TIMEOUT", "DEADLINE", "CONNECTION", "TEMPORARILY", "UNAVAILABLE")
    )


def generate_mock_image(label: str, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (800, 600), color=(210, 227, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([16, 16, 784, 584], outline=(25, 103, 210), width=10)
    draw.rectangle([40, 210, 760, 390], fill=(25, 103, 210))
    draw.text((70, 285), f"MOCK 4:3 - {label}", fill=(255, 255, 255))
    temp_path = out_path.with_suffix(".tmp.png")
    img.save(temp_path, format="PNG")
    os.replace(temp_path, out_path)


def generate_image_cloudflare(
    account_id: str, api_token: str, prompt: str, out_path: Path
) -> None:
    """Call Cloudflare Workers AI REST API to generate a 4:3 image."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    url = f"https://api.cloudflare.com/client/v4/accounts/{account_id}/ai/run/{CF_IMAGE_MODEL}"
    payload = json.dumps(
        {
            "prompt": prompt,
            "width": IMAGE_WIDTH,
            "height": IMAGE_HEIGHT,
            "steps": FLUX_STEPS,
        }
    ).encode("utf-8")

    backoff = INITIAL_BACKOFF_SEC

    for attempt in range(1, MAX_TRANSIENT_RETRIES + 1):
        req = urllib.request.Request(
            url,
            data=payload,
            headers={
                "Authorization": f"Bearer {api_token}",
                "Content-Type": "application/json",
                "User-Agent": "KNM-Slide-Inserter/1.0",
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=120) as resp:
                content_type = resp.headers.get("Content-Type", "").lower()
                raw_bytes = resp.read()

            if "application/json" in content_type or raw_bytes[:1] == b"{":
                parsed = json.loads(raw_bytes.decode("utf-8", errors="replace"))
                if not parsed.get("success", True):
                    err_text = json.dumps(parsed.get("errors") or parsed)
                    if is_quota_error(None, err_text):
                        raise QuotaExhaustedError(err_text)
                    raise RuntimeError(f"Cloudflare API error: {err_text}")

                result = parsed.get("result") or {}
                b64_img = result.get("image")
                if not b64_img:
                    raise RuntimeError(
                        f"Cloudflare JSON response missing 'result.image': {list(result.keys())}"
                    )
                image_bytes = base64.b64decode(b64_img)
            else:
                image_bytes = raw_bytes

            with Image.open(io.BytesIO(image_bytes)) as pil_img:
                normalized = ImageOps.exif_transpose(pil_img).convert("RGB")
                temp_path = out_path.with_suffix(".tmp.png")
                normalized.save(temp_path, format="PNG")
                os.replace(temp_path, out_path)

            if not is_valid_cached_image(out_path):
                raise RuntimeError(f"Saved image failed verification: {out_path}")
            return

        except urllib.error.HTTPError as http_err:
            err_body = http_err.read().decode("utf-8", errors="replace")
            full_msg = f"HTTP {http_err.code}: {err_body}"
            if is_quota_error(http_err.code, err_body):
                raise QuotaExhaustedError(full_msg) from http_err
            if is_transient_error(http_err.code, err_body) and attempt < MAX_TRANSIENT_RETRIES:
                print(
                    f"  [retry {attempt}/{MAX_TRANSIENT_RETRIES}] Transient error: {full_msg} "
                    f"(sleeping {backoff:.1f}s)"
                )
                time.sleep(backoff)
                backoff *= 2
                continue
            raise RuntimeError(full_msg) from http_err

        except QuotaExhaustedError:
            raise

        except Exception as exc:
            msg = str(exc)
            if is_quota_error(None, msg):
                raise QuotaExhaustedError(msg) from exc
            if is_transient_error(None, msg) and attempt < MAX_TRANSIENT_RETRIES:
                print(
                    f"  [retry {attempt}/{MAX_TRANSIENT_RETRIES}] Transient error: {msg} "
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


def remove_or_clear_prompt_shape(shape) -> None:
    """Remove the prompt shape cleanly from its parent XML element without touching other shapes."""
    sp_element = shape._element
    parent = sp_element.getparent()
    if parent is not None:
        parent.remove(sp_element)
    elif getattr(shape, "has_text_frame", False):
        shape.text_frame.clear()


def insert_image_into_slide(slide, img_path: Path, target: SlideTarget) -> None:
    """Insert image inside target bounds preserving aspect ratio, then remove prompt shape."""
    x, y, w, h = compute_fitted_box(
        img_path, target.left, target.top, target.width, target.height
    )
    remove_or_clear_prompt_shape(target.prompt_shape)
    slide.shapes.add_picture(str(img_path), Emu(x), Emu(y), width=Emu(w), height=Emu(h))


def save_presentation_safely(prs: Presentation, output_path: Path) -> None:
    temp_path = output_path.with_name(f".{output_path.stem}.tmp.pptx")
    prs.save(str(temp_path))
    os.replace(temp_path, output_path)


def select_starting_pairs(pairs: list[QuestionPair], start_slide_no: int) -> list[QuestionPair]:
    """Start at the question pair containing or starting at start_slide_no."""
    return [pair for pair in pairs if pair.end_slide >= start_slide_no]


def print_resume_command(script_name: str, source_pptx: Path, next_slide_no: int) -> None:
    print(
        f"Resume with: python {script_name} {source_pptx} <CF_ACCOUNT_ID> <CF_API_TOKEN> --start-slide {next_slide_no}"
    )


def main() -> None:
    (
        script_name,
        source_pptx,
        account_id,
        api_token,
        start_slide_no,
        mock_mode,
        ignored_slides,
    ) = parse_cli_args(sys.argv)

    if not source_pptx.is_file():
        print(f"Error: source presentation not found: {source_pptx}", file=sys.stderr)
        sys.exit(1)

    deck_stem = source_pptx.stem
    output_pptx = Path(f"{deck_stem}_updated.pptx")
    cache_dir = Path(f"generated_images_{deck_stem}")

    working_source = output_pptx if output_pptx.is_file() else source_pptx
    prs = Presentation(str(working_source))

    all_pairs = scan_question_pairs(prs, cache_dir, ignored_slides)
    target_pairs = select_starting_pairs(all_pairs, start_slide_no)

    cred_pool = build_cf_credential_pool(account_id, api_token)
    cred_idx = 0
    if not mock_mode:
        active_label, active_acct, active_tok = cred_pool[cred_idx]
        print(
            f"Active Cloudflare Workers AI account: {active_label} "
            f"({len(cred_pool)} account(s) available for failover) | Model: {CF_IMAGE_MODEL}"
        )
    else:
        active_acct, active_tok = "mock", "mock"

    last_updated_slide: Optional[int] = None
    images_generated_this_run = 0
    cached_images_reused = 0
    slides_updated_count = 0
    api_calls_made = 0
    halt_reason: Optional[str] = None
    next_or_failed_slide: Optional[int] = None

    ignored_str = ", ".join(str(n) for n in sorted(ignored_slides)) if ignored_slides else "none"
    print(
        f"Loaded '{working_source.name}' ({len(prs.slides)} slides). "
        f"Output: '{output_pptx.name}' | Cache: '{cache_dir}/' | "
        f"Detected pairs: {len(all_pairs)} | Start slide: {start_slide_no} | "
        f"Ignored slides: [{ignored_str}]"
        f"{' | MODE: MOCK' if mock_mode else ''}"
    )

    try:
        for pair in target_pairs:
            slide_list_str = ", ".join(str(t.slide_index_1based) for t in pair.targets)
            print(f"\n[{pair.label}] Slides [{slide_list_str}] -> cache '{pair.cache_path.name}'")

            if is_valid_cached_image(pair.cache_path):
                cached_images_reused += 1
                print(f"  Image status: CACHED ('{pair.cache_path}')")
            else:
                if not mock_mode and api_calls_made > 0 and PACING_DELAY_SEC > 0:
                    time.sleep(PACING_DELAY_SEC)

                while True:
                    try:
                        if mock_mode:
                            generate_mock_image(pair.label, pair.cache_path)
                        else:
                            generate_image_cloudflare(
                                active_acct, active_tok, pair.prompt_text, pair.cache_path
                            )
                        break
                    except QuotaExhaustedError as q_err:
                        if not mock_mode and cred_idx + 1 < len(cred_pool):
                            cred_idx += 1
                            next_label, active_acct, active_tok = cred_pool[cred_idx]
                            print(
                                f"  [failover] Daily neuron/rate limit hit on current account ({q_err}); "
                                f"switching to {next_label} and retrying {pair.label}..."
                            )
                            continue
                        halt_reason = f"Daily neuron / rate limit reached across all accounts: {q_err}"
                        next_or_failed_slide = pair.start_slide
                        raise

                api_calls_made += 1
                images_generated_this_run += 1
                print(f"  Image status: GENERATED ('{pair.cache_path}')")

            inserted_slides: list[int] = []
            for target in pair.targets:
                slide_obj = prs.slides[target.slide_index_1based - 1]
                insert_image_into_slide(slide_obj, pair.cache_path, target)
                inserted_slides.append(target.slide_index_1based)
                last_updated_slide = target.slide_index_1based
                slides_updated_count += 1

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
        resume_slide = (
            last_updated_slide + 1 if last_updated_slide is not None else start_slide_no
        )
        next_or_failed_slide = resume_slide
        print_resume_command(script_name, source_pptx, resume_slide)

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
