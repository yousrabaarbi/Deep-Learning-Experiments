# Deep learning: robustness and transfer learning

Rayane Baghdad Jamai and Yousra Baarbi | Al Akhawayn University

Two separate studies, ten executed Kaggle notebooks.

## 01 — Face recognition robustness (EXP01–05)
Frozen FaceNet-style and ArcFace-style encoders on LFW. Clean benchmark, 25 perturbations, paired statistics, detector ablation and rotation/landmark proxy. Mean rank-1 under quality changes: 73.73% vs 89.11%; under 45-degree rotation: 70.00% vs 12.26%. No face model training or fine-tuning was conducted. This is a benchmark, not a deployed attendance system.

## 02 — CIFAR-10 transfer learning (EXP06–10)
ImageNet-pretrained ResNet-18, 40,000 training / 10,000 validation / 10,000 test images. Frozen, partial and full fine-tuning, optimizer and regularization experiments. Final validation-selected checkpoint: 95.01% validation and 94.81% independent test accuracy, compared with 84.03% frozen.

## Repository layout
Each study contains original executed notebooks and aggregate results, with the face study retaining its supplied source and tests. The `deliverables/` directory contains the combined manuscript, slides and speaker notes. `notebook_audit.csv` records notebook checks.

## Reproduction
The notebooks retain the original Kaggle paths and saved outputs. Run sequentially within each study in Kaggle using the original private inputs and cumulative backups as described in the notebooks. This package is an archive of executed experiments, not a standalone one-click runner. Raw datasets, model weights and intermediate per-image predictions are not included in the lightweight results archives. Keep full backups separately. Check model/data licensing and institutional privacy requirements before publishing; keep the repository private until reviewed.

## Limitations
The face results compare particular checkpoints and a shared crop pipeline, not isolated losses or real classroom performance. The CIFAR-10 experiments use one seed and combine changes to regularization and training length. CIFAR-10 fine-tuning does not satisfy a requirement to fine-tune a face recognition model.

## AI assistance
ChatGPT assisted with experimental code, debugging, statistics explanations, and drafting the deliverables. The recorded Kaggle outputs were supplied by the authors. Verify all claims before submission.
