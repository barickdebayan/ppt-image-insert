# Automated Question Image Inserter (`insert_image.py`)

Generates images for slide decks using **Cloudflare Workers AI** (`@cf/black-forest-labs/flux-1-schnell`) and inserts them non-destructively into `.pptx` presentations such as `KNM_Werk_en_Inkomen.pptx`.

## Overview

- **Model & Endpoint:** Calls Cloudflare Workers AI (`https://api.cloudflare.com/client/v4/accounts/{account_id}/ai/run/@cf/black-forest-labs/flux-1-schnell`) using Python's built-in `urllib.request` with JSON payload `{"prompt": ..., "steps": 4}` (no `width` or `height` parameters).
- **Multi-Account Failover:** Cycles automatically through up to three configured Cloudflare account/token pairs (`CF_ACCOUNT_ID` + `CF_API_TOKEN`, `CF_ACCOUNT_ID_2` + `CF_API_TOKEN_2`, `CF_ACCOUNT_ID_3` + `CF_API_TOKEN_3`) when a daily neuron or rate limit is reached.
- **Slide & Group Geometry Handling:** Recursively scans shapes (including nested grouped shapes), converts coordinates to slide-level EMUs, fits generated images inside target bounds without aspect-ratio distortion, removes the prompt shape XML node, and adds the picture onto the slide.
- **Artifact-Only Workflow:** `.github/workflows/insert-images.yml` runs manually via `workflow_dispatch`, uploads `*_updated.pptx` and `generated_images_*/` as a workflow artifact (`deck-output-slide-<start_slide_no>`), and does not commit output files back to the repository.

## Repository Files

- `insert_image.py` — Scans slides for `Image Prompt:` text or table cells, groups consecutive matching question slides (up to two slides per pair), caches generated PNGs under `generated_images_<deck_stem>/`, and saves incremental updates to `<deck_stem>_updated.pptx`.
- `.github/workflows/insert-images.yml` — GitHub Actions workflow (`workflow_dispatch`) that runs `insert_image.py` and uploads the generated PPTX and image cache as a workflow artifact.
- `requirements.txt` — Python dependencies (`python-pptx` and `Pillow`).

---

## Step-by-Step Setup

### Step 1: Prepare Repository Files

1. Ensure `insert_image.py`, `.github/workflows/insert-images.yml`, and `requirements.txt` are up to date on your target branch.
2. Confirm the source presentation (for example, `KNM_Werk_en_Inkomen.pptx`) is present in the repository root.
3. Verify `requirements.txt` contains `python-pptx` and `Pillow`.

### Step 2: Create Cloudflare Workers AI Credentials

1. Sign in to the **Cloudflare Dashboard**.
2. Open **Workers & Pages** (or **Workers AI**) and copy your **Account ID**.
3. Create an API token scoped to your **Account** with **Workers AI** permissions (**Read** and **Edit**).
4. Copy the generated API token immediately (Cloudflare displays it only once).
5. *(Optional)* Repeat Steps 2–4 for up to two additional Cloudflare accounts if you want automatic multi-account failover.

### Step 3: Add GitHub Repository Secrets

In your GitHub repository, go to **Settings -> Secrets and variables -> Actions -> New repository secret** and add:

- `CF_ACCOUNT_ID` — Primary Cloudflare Account ID
- `CF_API_TOKEN` — Primary Cloudflare API Token
- `CF_ACCOUNT_ID_2` *(optional)* — Second Cloudflare Account ID
- `CF_API_TOKEN_2` *(optional)* — Second Cloudflare API Token
- `CF_ACCOUNT_ID_3` *(optional)* — Third Cloudflare Account ID
- `CF_API_TOKEN_3` *(optional)* — Third Cloudflare API Token

---

## Step-by-Step Execution

### Step 4: Run a Mock Dry Run First (Recommended)

Before spending daily Workers AI quota on a full run, verify slide pairing, ignored slides, and artifact output in mock mode:

1. Open **Actions -> Insert Question Images into PPTX -> Run workflow**.
2. Select the branch containing your updated files.
3. Enter the workflow inputs:
   - `source_pptx`: `KNM_Werk_en_Inkomen.pptx`
   - `start_slide_no`: `1`
   - `ignore_slides`: `1,2,19,36,57,74,95,116,133,158,187,204`
   - `mock_test`: `true`
4. Click **Run workflow** and wait for completion.
5. Inspect the `Run insert_image.py` log:
   - Confirm `MODE: MOCK`, the expected `Detected pairs` count, `Start slide`, and `Ignored slides`.
   - Verify ignored slides and non-question/divider slides are not treated as target slides or merged across breaks.
   - Check the final `--- Summary ---` block.
6. Download the `deck-output-slide-1` artifact from the workflow summary page and spot-check slides in `KNM_Werk_en_Inkomen_updated.pptx` to confirm image placement, aspect ratio, and removal of `Image Prompt:` shapes.
7. Do not reuse mock-generated PNGs or a mock-updated PPTX for live generation—start a fresh live run from `start_slide_no: 1` with `mock_test: false`.

### Step 5: Run Live Image Generation with Cloudflare Workers AI

1. Open **Actions -> Insert Question Images into PPTX -> Run workflow**.
2. Select your target branch.
3. Enter the workflow inputs:
   - `source_pptx`: `KNM_Werk_en_Inkomen.pptx`
   - `start_slide_no`: `1`
   - `ignore_slides`: `1,2,19,36,57,74,95,116,133,158,187,204`
   - `mock_test`: `false`
4. Click **Run workflow**.
5. Monitor the logs to confirm `Active Cloudflare Workers AI account`, image generation progress, slide insertions, and any automatic failover (`[failover]`) if an account hits its daily limit.

### Step 6: Download Artifacts and Resume Across Runs (If Needed)

Because the workflow does not push generated files back to Git:

1. After each run finishes (whether complete or halted on daily quota), open the completed workflow run in **Actions** and download the `deck-output-slide-<start_slide_no>` zip under **Artifacts**.
2. If all configured accounts hit their daily limit before all question pairs finish, check the log output for `Last slide updated in this run` and the suggested `--start-slide <N>` resume slide.
3. Trigger a new `workflow_dispatch` run with `start_slide_no` set to the next slide (and the same `ignore_slides` and `source_pptx` values) to continue.

---

## Local CLI Usage

Install dependencies locally:

```bash
pip install -r requirements.txt

Run live generation locally:

```bash
python insert_image.py KNM_Werk_en_Inkomen.pptx <CF_ACCOUNT_ID> <CF_API_TOKEN> \
  --start-slide 1 \
  --ignore-slides 1,2,19,36,57,74,95,116,133,158,187,204

  ```bash
  python insert_image.py KNM_Werk_en_Inkomen.pptx mock mock \
  --mock \
  --start-slide 1 \
  --ignore-slides 1,2,19,36,57,74,95,116,133,158,187,204
