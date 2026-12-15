# Sparse-Attention Distillation for Fast Protein Contact Prediction (Synthetic Example Paper)

Authors: A. Chen, B. Lin, C. Zhao (Synthetic Benchmark Lab, 2026)

## 1. Introduction
Deep Evoformer-style models achieve high protein contact accuracy but incur O(L^2) memory scaling, restricting inference on long multi-domain proteins (>1,200 residues) on single-GPU academic clusters. Prior linear-attention approximations reduce latency by 2.1x but drop Top-L/5 long-range precision by 6.4 percentage points (Prior Baseline B1).

## 2. Method
We introduce Sparse-Anchor Attention Distillation (SAAD), which selects k=64 conserved anchor residues via MSA entropy and distills pairwise attention maps from a frozen full-attention teacher.
Figure 1: Conceptual schematic of the two-stage SAAD architecture (anchor selection + pairwise KL distillation).

## 3. Experiments & Results
Evaluated on 148 non-redundant long-chain test proteins (length 600–1,600 residues, single A100-40GB GPU, n = 3 runs).
Table 1: Benchmark comparison of Top-L/5 long-range precision (%), peak GPU memory (GB), and inference latency (s/protein).
- Full Teacher: 81.4% precision, 34.2 GB memory, 19.6 s latency
- Linear Baseline (B1): 75.0% precision, 11.8 GB memory, 9.3 s latency
- SAAD (Ours, k=64): 80.7% precision, 12.4 GB memory, 6.1 s latency (3.2x speedup, 63.7% memory reduction vs. teacher)

Figure 2: Precision vs. chain length scaling curves showing SAAD maintains >79% Top-L/5 precision up to 1,500 residues.

## 4. Limitations
SAAD relies on MSA depth >= 30 sequences for reliable anchor entropy estimation; performance on orphan single-sequence proteins drops by 8.2% and remains an open limitation.
