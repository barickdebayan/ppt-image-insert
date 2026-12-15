# PPTX Question Image Generator & Inserter

Automates generating 4:3 illustrations with the official `google-genai` SDK (`from google import genai`) and inserting them non-destructively into PowerPoint presentations using `python-pptx` and `Pillow`.

Designed for decks where questions (such as `Vraag 1`–`Vraag 104`) span consecutive slides—typically a question slide followed by an `antwoord` / `uitleg` slide—sharing the same `Image Prompt:`. Each question generates **one** image, caches it locally, and reuses that same image across its paired slides.

## How It Works

1. **Sequential Gate:** Processes question pairs in a single blocking loop—advancing only after the image is verified on disk **and** inserted into its target slide(s).
2. **One Image Per Question + Cache:** Saves each question's image to `generated_images_<deck_name>/vraag_XXX.png` (4:3 aspect ratio where supported) and reuses valid cached images on later runs to avoid spending quota twice.
3. **Non-Destructive Slide Insertion:** Locates the shape containing `Image Prompt:`, captures its bounding box (`left`, `top`, `width`, `height`) and z-order, inserts the fitted image without stretching/distortion, and removes/clears the prompt shape while keeping headers, footers, text boxes, and formatting untouched.
4. **Safe Checkpointing & Resume:** Never overwrites the original `.pptx` file. Saves progress to `<deck_name>_updated.pptx` (and loads `<deck_name>_updated.pptx` as the working base on subsequent runs if present). On quota/rate-limit (`HTTP 429` / `RESOURCE_EXHAUSTED`) or fatal errors, stops immediately, saves progress, prints the last slide updated in the run, and prints the resume command.

## Repository Layout

Place your source `.pptx` file in the working directory where you run the script:

```text
.
├── insert_image.py
├── README.md
├── requirements.txt
├── KNM_Wonen.pptx                 # Example source deck (never overwritten)
├── KNM_Wonen_updated.pptx         # Created/updated automatically
└── generated_images_KNM_Wonen/    # Created automatically for cached PNGs
    ├── vraag_001.png
    └── ...
