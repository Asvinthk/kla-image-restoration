# KLA — ECG Image Restoration & Signal Recovery (Hybrid Mamba-CNN)

> Competition project: restore degraded ECG images and reconstruct 12-lead signals. Hybrid **Mamba + CNN + YOLO** pipeline with per-lead signal metrics.

**Stack:** PyTorch 2.10 · Mamba-SSM 2.3.2 (bidirectional) · YOLO · CUDA 13 · Accelerate

---

## Why this stands out

- **Hybrid architecture:** \Hybrid_MC_Model\ (\hybrid-mc-model-fixed.ipynb\) combines local Conv2d context + bidirectional Mamba over width (\BiDir_Mamba\, \DeepHybridBlock\) for 12-lead signal recovery.
- **Detection-guided cropping:** YOLO (\est.pt\) detects 12 lead regions per image ? normalized boxes ? per-lead signal extraction.
- **Kaggle-ready:** pinned Torch/CUDA/mamba wheels (see notebook cell 1), handles \processed_pt/*.pt\ datasets, 30-epoch CosineAnnealing training with MSE+grad+correlation loss.
- **Evaluation:** per-lead Pearson correlation, SNR, PSNR, beat-time error; visualization of GT vs pred per lead.

## Files

| File | Role |
|---|---|
| \hybrid-mc-model-fixed.ipynb\ | **Main** — fixed dataset + Hybrid_MC_Model + training loop |
| \hybrid-mc-model.ipynb\ | Earlier variant |
| \kla-model (15).ipynb\ | Experiment log |
| \ugment_team_deck.py\ | Augments \	eam_image_restoration_report.pptx\ |
| \uild_restormer_report.js\ | Generates Restormer report deck |
| \	eam_image_restoration_report.pptx\ / \output.pptx\ | Team presentation |
| \submission_sample.csv\ | 5-line preview of \submission.csv\ (full 133 MB excluded — see .gitignore) |

## Quick start

\\\ash
# Kaggle: run cells top-to-bottom on T4 ×2 with internet enabled
# Local:
pip install -r requirements.txt
# download dataset: processed_pt/*.pt + YOLO best.pt -> place per notebook paths
jupyter lab hybrid-mc-model-fixed.ipynb
\\\

> **Data:** \processed_pt/*.pt\ (3980 samples) and \est.pt\ are not committed (see \.gitignore\). See \submission_sample.csv\ for output format. Full \submission.csv\ (139M rows) exceeds GitHub's 100 MB limit — excluded intentionally.

## Model sketch

\\\
Input: (B, 12, 3, H, W)  — 12 cropped lead images per ECG
  ? DeepHybridBlock ×4: Conv2d residual + BiDir_Mamba over (H*C) width tokens
Output: (B, 12, T)  — 12 reconstructed signals
Loss: 1.0*MSE + 0.2*grad_L1 + 0.07*correlation
\\\

See notebook cells: \WidthPositionalEncoding\ ? \Temporal_former\ ? \HybridBlock\ ? \BiDir_Mamba\ ? \Hybrid_MC_Model\.

## Results (from notebook logs)

- Train Total 0.008 / Val 0.016 (MSE 0.002/0.008) on short test run.
- Full 30-epoch run + metrics: see last cells (\plot_predictions\, \pearson_corr\, \snr_per_lead\, \psnr_per_lead\).

## Resume bullet (copy-ready)

> **KLA ECG Restoration** — Designed Hybrid Mamba-CNN that reconstructs 12-lead ECG signals from degraded images (YOLO-guided lead detection, bidirectional Mamba over width); trained with composite MSE/grad/correlation loss, evaluated via Pearson/SNR/PSNR.

## Reproducibility

- Torch 2.10 / CUDA 13 wheels pinned in notebook cell 1 — don't \pip install mamba-ssm\ from PyPI (source build).
- Seeds via \ccelerate.utils.set_seed\; \TORCH_DISTRIBUTED_DEBUG=DETAIL\ for multi-GPU debug.

---
*Note: large artifacts (\submission.csv\, \*.pt\, \*.pth\) are gitignored — see \submission_sample.csv\ for format.*
