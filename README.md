# KLA Image Restoration — RestormerSR (Denoising + 2x Super-Resolution)

> Competition project for **KLA AI Hack x IIT-H 2026**: restore noisy, low-resolution grayscale images (`128x128`) into clean high-resolution outputs (`256x256`) using an adapted **Restormer** backbone with an HR residual refinement head.

**Stack:** PyTorch · Official Restormer (`swz30/Restormer`) · Hugging Face Accelerate (2x T4, fp16) · Einops

---

## Overview

- **Pretrained backbone:** Loads the official [swz30/Restormer](https://github.com/swz30/Restormer) architecture (`dim=48`, `num_blocks=[4, 6, 6, 8]`, `heads=[1, 2, 4, 8]`, `BiasFree` LayerNorm) warm-started from Gaussian grayscale blind denoising weights.
- **2x HR adaptation (`RestormerSR`):** Separates LR feature restoration from HR reconstruction — bilinear/ICNR PixelShuffle 2x upsampling + ESRGAN-style RRDB refinement + learnable residual gate (`gamma`) added to a bicubic baseline (`output = bicubic(input) + gamma * correction`).
- **Training recipe:** Progressive LR patch curriculum (`32 -> 48 -> 64 -> 96 -> 128` with batch sizes `16 -> 12 -> 8 -> 6 -> 4`), `1.0 * Charbonnier + 0.02 * FFT` loss, AdamW (`lr=3e-4`), 35 epochs, `fp16` DDP via `accelerate`, EMA evaluation, and top-k SWA checkpoint averaging.
- **Inference:** Full-image forward pass (with Gaussian-weighted overlap tiling fallback for larger inputs) and optional 8-way geometric Test-Time Augmentation (TTA).

## Files

| File | Role |
|---|---|
| `kla-model (15).ipynb` | **Main** — RestormerSR training, validation, TTA, and submission generation |
| `build_restormer_report.js` | Generates the RestormerSR presentation deck (`pptxgenjs`) |
| `augment_team_deck.py` | Integrates RestormerSR slides into the team report deck |
| `team_image_restoration_report.pptx` / `output.pptx` | Team presentation decks |
| `submission_sample.csv` | 5-line preview of `submission.csv` (`id,npy_base64` for `256x256` float32 arrays) |
| `requirements.txt` | Python dependencies for notebook & deck scripts |

## Quick start

```bash
# Kaggle: run kla-model (15).ipynb top-to-bottom on 2x T4 GPU with internet enabled
# Local:
pip install -r requirements.txt
jupyter lab "kla-model (15).ipynb"
```

> **Note:** Paired `.npy` datasets, model checkpoints (`*.pt`, `*.pth`), and the full `submission.csv` are excluded via `.gitignore`. See `submission_sample.csv` for the submission format.

## Results (from notebook & team report)

| Model | Source | PSNR (dB) | SSIM |
|---|---|---|---|
| Bicubic | Notebook baseline | 22.9112 | 0.5568 |
| NAFNetSR | Team reference deck | 26.39 | 0.7552 |
| SCUNetSR | Team reference deck | 27.28 | 0.7826 |
| **RestormerSR** | **Notebook (`kla-model (15).ipynb`)** | **27.8333** | **0.7647** |

- Epoch 35 validation log: `27.96` PSNR / `0.7698` SSIM (`+4.9221 dB` PSNR and `+0.2079` SSIM over bicubic in the final baseline comparison).

## Reproducibility

- Unclipped noisy LR `.npy` inputs are sanitized for `NaN`/`Inf` before entering the network; predictions are clamped to `[0, 1]` at output.
- Spatial augmentations (flips/rotations) are applied consistently to paired LR and HR tensors.
- During warm-up freeze, the backbone remains DDP-safe by setting `LR = 0` rather than toggling `requires_grad`.
