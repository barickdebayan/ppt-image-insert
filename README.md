# Automated Question Image Inserter

A Python utility that generates AI images using **Cloudflare Workers AI** and automatically inserts them into PowerPoint (`.pptx`) presentations, replacing existing `Image Prompt:` placeholders.

Images are generated in **1152 × 768 (3:2 landscape)** format and positioned to fit the original placeholder.

## Features

- **AI image generation:** Supports multiple Cloudflare Workers AI models.
- **Automatic PowerPoint editing:** Detects and replaces `Image Prompt:` placeholders, including grouped shapes and table cells.
- **3:2 image output:** Generates landscape images with automatic cropping when required.
- **Multiple-account failover:** Supports up to three Cloudflare accounts to distribute daily usage.
- **Moderation handling:** Retries flagged prompts, attempts a fallback model, and skips unsuccessful slides.
- **Image caching:** Reuses generated images for identical prompts and consecutive slides.
- **Resume support:** Continues processing from previously updated presentations.
- **Mock testing:** Allows workflow testing without consuming Cloudflare AI quota.
- **GitHub Actions integration:** Supports manual execution through repository workflows.

## Supported Models

| Model | Description |
|---|---|
| `@cf/black-forest-labs/flux-2-klein-4b` | Default model; native 3:2 size support. |
| `@cf/bytedance/stable-diffusion-xl-lightning` | Native size support; supports negative prompts. |
| `@cf/black-forest-labs/flux-1-schnell` | Square output, center-cropped to 3:2. |

Select the model through the GitHub Actions workflow or the `CF_IMAGE_MODEL` environment variable.

## Repository Structure

```text
.
├── insert_image.py
├── requirements.txt
├── .github/
│   └── workflows/
│       └── insert-images.yml
└── ABCD.pptx
```

- `insert_image.py` – Main image generation and PowerPoint insertion script.
- `requirements.txt` – Python dependencies (`python-pptx` and `Pillow`).
- `insert-images.yml` – GitHub Actions workflow for executing the script.
- `ABCD.pptx` – Example source presentation. Place your presentation in the repository root.

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure Cloudflare Workers AI

Create a Cloudflare API token with **Workers AI Read and Edit permissions** and obtain your Cloudflare Account ID.

Add the following secrets under **GitHub Repository → Settings → Secrets and variables → Actions**:

| Secret | Required |
|---|---|
| `CF_ACCOUNT_ID` | Yes |
| `CF_API_TOKEN` | Yes |
| `CF_ACCOUNT_ID_2` | Optional |
| `CF_API_TOKEN_2` | Optional |
| `CF_ACCOUNT_ID_3` | Optional |
| `CF_API_TOKEN_3` | Optional |

Additional accounts must be different Cloudflare accounts to provide additional quota. Both the Account ID and API token must be configured for each account.

## Running Through GitHub Actions

1. Navigate to **Actions → Insert Question Images into PPTX**.
2. Select **Run workflow** and choose the target branch.
3. Configure the workflow inputs.
4. Select the image generation model.
5. Enable `mock_test` for a test run, or disable it for actual image generation.
6. Run the workflow.
7. Download the generated presentation and images from the workflow artifacts.

### Workflow Inputs

| Input | Description | Default |
|---|---|---|
| `source_pptx` | Source presentation filename in the repository root. | Required |
| `start_slide_no` | First slide to process (1-based). | `1` |
| `ignore_slides` | Comma-separated slide numbers to skip. | Empty |
| `image_model` | Image generation model. | Flux 2 Klein 4B |
| `commit_outputs` | Commit generated presentations and cached images to the repository. | `false` |
| `mock_test` | Generate placeholder images instead of calling Cloudflare. | `false` |

## Running Locally

Install the dependencies:

```bash
pip install -r requirements.txt
```

Configure your Cloudflare credentials:

```bash
export CF_ACCOUNT_ID=your_account_id
export CF_API_TOKEN=your_api_token

# Optional additional accounts
export CF_ACCOUNT_ID_2=your_second_account_id
export CF_API_TOKEN_2=your_second_api_token

# Optional model selection
export CF_IMAGE_MODEL=@cf/black-forest-labs/flux-2-klein-4b
```

Run the script:

```bash
python insert_image.py ABCD.pptx <CF_ACCOUNT_ID> <CF_API_TOKEN> \
  --start-slide 1 \
  --ignore-slides 1,2,19,36
```

Add `--mock` to generate placeholder images without calling Cloudflare:

```bash
python insert_image.py ABCD.pptx <CF_ACCOUNT_ID> <CF_API_TOKEN> --mock
```

## Output and Resuming

The script generates:

- **Updated presentation:** `<deck_stem>_updated.pptx`
- **Generated images:** `generated_images_<deck_stem>/`
- **Image filenames:** `vraag_NNN_1152x768.png`

The updated presentation is saved after processing each question.

For interrupted or quota-limited runs, commit the updated presentation and image cache to the repository. The next run reuses cached images and continues processing slides that still contain `Image Prompt:` placeholders.

Enable `commit_outputs` in GitHub Actions to automate this process.

To start from scratch, remove the previous `_updated.pptx` file and corresponding `generated_images_*` directory.

## Configuration

Important settings in `insert_image.py`:

| Setting | Default | Description |
|---|---|---|
| `TARGET_WIDTH` | `1152` | Generated image width. |
| `TARGET_HEIGHT` | `768` | Generated image height. |
| `FIT_MODE` | `cover` | `cover` crops to fill; `contain` fits the whole image. |
| `CF_IMAGE_MODEL` | Flux 2 Klein 4B | Primary generation model. |
| `CF_FALLBACK_MODEL` | SDXL-Lightning | Fallback model after moderation failures. |
| `FLAGGED_MAX_ATTEMPTS` | `3` | Maximum primary-model attempts for flagged prompts. |
| `SDXL_STEPS` | `8` | Generation steps for SDXL-Lightning. |
| `SLOT_MAX_SLIDE_FRACTION` | `0.6` | Maximum slide fraction for a detected image slot. |

## Troubleshooting

| Issue | Suggested action |
|---|---|
| Cloudflare HTTP 429 / quota exceeded | Wait for the daily quota reset, configure additional accounts, or reduce image dimensions. |
| Only one account detected | Verify the names and values of additional GitHub secrets. |
| Duplicate account ID | Configure distinct Cloudflare accounts. |
| Image flagged by moderation | Edit the corresponding prompt in PowerPoint and rerun. |
| Images appear square | Use Flux 2 Klein 4B or SDXL-Lightning and clear old cached outputs if necessary. |
| Prompt placeholder not detected | Ensure the text starts with `Image Prompt:` (case-insensitive). |
| Images disappear after resuming | Ensure the updated presentation and image cache are committed before the next run. |
| No image inserted | Check workflow logs for skipped slides, moderation failures, or quota exhaustion. |

## Notes

- The daily free Workers AI allocation is **10,000 neurons per account**, resetting at 00:00 UTC, subject to Cloudflare's current plan and quota policies.
- Image generation costs and neuron consumption vary by model and output dimensions.
- See [Cloudflare Workers AI pricing](https://developers.cloudflare.com/workers-ai/platform/pricing/) for current pricing.
- Mock-generated outputs are for testing only. Start live generation from the original presentation.

## Requirements

- Python 3
- `python-pptx`
- `Pillow`
- Cloudflare Workers AI credentials (for live generation)
- GitHub Actions (for automated execution)
