# mamba-ecg

Multimodal ECG arrhythmia classifier (AAMI EC57: N, S, V, F, Q). It feeds raw beats into a Mamba branch and Adaptive Superlet scalograms into a Vision-Mamba branch, then fuses both with a cross-modal bidirectional Mamba. Training uses MIT-BIH with the inter-patient DS1/DS2 split, and INCART is the out-of-distribution test set.

Everything is in [`mamba_ecg.ipynb`](mamba_ecg.ipynb).

## Frozen model and report

The model is **frozen** at the notebook's default `Config`:

* 1D branch: 2 Mamba blocks, no FFN (`ffn_1d="none"`).
* 2D branch: 2 bidirectional Vision-Mamba blocks; fusion: 2 bidirectional blocks.
* Per-modality pooling, EMA 0.998, patient-relative input, focal loss (γ = 2).
* 224,757 parameters; 10–17 min per seed on a Kaggle T4.

Its checkpoints are `outputs/kaggle_plain/outputs/best_plain_plain_none_s{0,1,2}.pt`. Further changes are not planned. The write-up is the technical report doc: https://claude.ai/artifact/Lq8kzP4YDYwXmxuk2i91WM

Submission documents (regenerate from the scripts next to them):

* `report/` — GEU Major Project Progress Report (`make_figures.py`, then `build_report.py`).
* `paper/` — IEEE conference paper on the official A4 template (`make_paper_figures.py`, then `build_paper.py`).

## Results

Macro-F1 over N, S, V, F, mean ± std over 3 seeds, inter-patient (trained on DS1, never on test patients). Raw files are in `outputs/kaggle_plain/outputs/`; per-class metrics in `plain_none_ds2_metrics.json`.

| Test set | Macro-F1 | Per seed (0, 1, 2) |
|---|---|---|
| MIT-BIH DS2 | **0.604 ± 0.002** | 0.606, 0.604, 0.603 |
| INCART (out-of-distribution) | **0.617 ± 0.018** | 0.620, 0.632, 0.598 |

DS2 per class (mean over seeds): N F1 0.969, S F1 0.342 (Se 0.303), V F1 0.880, F F1 0.227. DS2 accuracy 93.8 ± 0.7%.

What the evidence supports:

* N and V beats are classified well on both test sets.
* **S beats are the main weakness** (DS2 S sensitivity ≈ 0.30). Most missed S beats come from record 232, and most false S predictions come from the atrial fibrillation/flutter records 202, 219 and 222.
* F beats are poor, especially on INCART (F1 ≈ 0.05); almost all DS2 F beats are in record 213.
* Component ablations of the final model (Superlet vs plain CWT, learned fusion vs averaging) are future work.

## Local (uv)

```powershell
uv sync
```

```powershell
uv run jupyter lab
```

Quick end-to-end check (a few records, 1 short epoch):

```powershell
$env:SMOKE = "1"; uv run jupyter nbconvert --to notebook --execute mamba_ecg.ipynb --output outputs/smoke_run.ipynb
```

`pyproject.toml` pulls CUDA 12.8 PyTorch wheels for the local GPU.

## Kaggle

The first cell installs `wfdb` with uv. Kaggle already provides torch, numpy and the other libraries. The notebook downloads MIT-BIH and INCART from PhysioNet, so **Internet must be ON**, which requires a phone-verified Kaggle account. Use a **GPU T4** accelerator.

Push with the Kaggle CLI (installed by `uv sync`). The CLI reads the token from `KAGGLE_API_TOKEN` in `.env`, which is git-ignored. The push folder `kaggle/` holds only the metadata and a copy of the notebook, so `.env` is never uploaded.

```powershell
Copy-Item mamba_ecg.ipynb kaggle\ -Force; uv run --env-file .env kaggle kernels push -p kaggle --accelerator NvidiaTeslaT4
```

```powershell
uv run --env-file .env kaggle kernels status bigsparsh/mamba-ecg-arrhythmia
```

```powershell
uv run --env-file .env kaggle kernels output bigsparsh/mamba-ecg-arrhythmia -p outputs/kaggle
```

The results land in `outputs/`: `results.json`, the confusion matrices, `history.csv` and the best checkpoint.

## Google Colab

There are four Colab notebooks. Each is the main notebook with one experiment switched on:

| Notebook | Switched on | Writes | Time on a T4 |
|---|---|---|---|
| `colab/mamba_ecg_v2.ipynb` | §13 v2 ladder (`RUN_V2 = True`) | `v2_results.csv`, `v2_histories.csv`, `v2_probs/` | about 3.5 h |
| `colab/mamba_ecg_final.ipynb` | §14 fusion re-test (`RUN_FUSION = True`) | `fusion_results.csv`, `fusion_check_results.csv`, `fusion_probs/` and their histories | about 2 h |
| `colab/mamba_ecg_seq.ipynb` | §15 beat-sequence Mamba (`RUN_SEQ = True`) | `seq_results.csv`, `seq_histories.csv`, `seq_probs/` | about 2.5–3 h |
| `colab/mamba_ecg_plain.ipynb` | §16 run that trained the final model (`RUN_PLAIN = True`) | `plain_results.csv`, `plain_check_results.csv`, `plain_probs/` and their histories | about 3.5 h |

1. Go to colab.research.google.com, choose **File → Upload notebook**, and pick one of the notebooks.
2. Go to **Runtime → Change runtime type** and choose **T4 GPU**.
3. Choose **Runtime → Run all**. Approve the Google Drive prompt in the first cell.

The outputs go to `MyDrive/mamba-ecg/outputs` on Google Drive, along with the checkpoints. Both notebooks share this folder, so the main model trained by one is reused by the other.

If Colab disconnects, run all cells again. The main model and every finished run are reloaded from Drive and skipped. Only the run that was in progress repeats.

Set `COLAB_DRIVE = False` in the first cell to keep outputs in `/content` instead. They are then lost when the runtime ends.
