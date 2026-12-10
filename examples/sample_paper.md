# ThermoGate: Adaptive Thermal-Aware Scheduling for Edge Vision Transformers
*(Illustrative Synthetic Demo Paper — NOT an official competition case)*

**Authors:** A. Lin, B. Zhao, C. Chen (Demo Research Lab, 2026)

## Abstract
Deploying Vision Transformers (ViTs) on fanless edge devices suffers from thermal throttling after 180 s of continuous inference, causing up to 41.2% latency spikes. Existing static quantization baselines (Prior Work: Static-INT8, Liu et al., 2024) trade fixed accuracy loss (-2.1% Top-1) even under cool operating regimes. We propose **ThermoGate**, a lightweight closed-loop token-pruning scheduler guided by on-chip temperature telemetry. Across ImageNet-1K validation (n = 50,000, ambient 25 °C, Jetson Orin Nano 15 W), ThermoGate reduces p99 latency from 48.6 ± 1.4 ms to 29.4 ± 0.8 ms (-39.5%, p < 0.001) while keeping Top-1 accuracy at 79.8 ± 0.1% (within 0.3% of unthrottled FP16).

## 1. Introduction
Continuous edge vision workloads trigger SoC thermal limits (85 °C) within 3 minutes. Prior static compression methods (Liu et al., 2024; Park et al., 2025) cannot adapt to transient thermal headroom, leaving performance unused when cool or violating SLA when hot.

## 2. Method: ThermoGate Architecture
Fig. 1: Conceptual schematic of the ThermoGate closed-loop thermal-aware token scheduler (schematic illustration, not empirical data). A 2-layer PID-inspired thermal predictor estimates junction temperature 5 s ahead and outputs a pruning ratio r(t) in [0.0, 0.35].

The pruning objective balances latency and accuracy via:
L_sched = alpha * max(0, T_pred - T_target) + beta * (1 - Acc_est(r))   (1)
where T_target = 78 °C, alpha = 0.7, beta = 0.3.

## 3. Experimental Setup
- Hardware: NVIDIA Jetson Orin Nano (15 W mode, fanless passive heatsink, ambient 25 ± 1 °C).
- Dataset & Sample Size: ImageNet-1K validation split (n = 50,000 images), 30-minute sustained stress runs (3 repeated trials).
- Baselines (Prior Work): FP16-Unpruned, Static-INT8 (Liu et al., 2024), Dynamic-EViT (Park et al., 2025).

## 4. Results
Table 1: Sustained 30-minute edge inference benchmark on ImageNet-1K (ambient 25 °C, n = 50,000, mean ± std over 3 runs).

| Method | Source | Top-1 Acc (%) | p99 Latency (ms) | Peak SoC Temp (°C) |
| :--- | :--- | :---: | :---: | :---: |
| FP16-Unpruned | Baseline | 80.1 ± 0.1 | 48.6 ± 1.4 | 89.2 ± 0.6 |
| Static-INT8 (Liu et al., 2024) | Prior Work | 78.0 ± 0.2 | 35.1 ± 1.1 | 83.4 ± 0.5 |
| Dynamic-EViT (Park et al., 2025) | Prior Work | 79.2 ± 0.2 | 37.8 ± 1.2 | 85.1 ± 0.7 |
| ThermoGate (Ours) | This Paper | 79.8 ± 0.1 | 29.4 ± 0.8 | 77.6 ± 0.4 |

Fig. 2: Empirical 30-minute temperature and p99 latency trajectory under sustained load (empirical data, n = 3 runs). ThermoGate stabilizes SoC temperature at 77.6 °C with zero thermal-throttling spikes.

## 5. Limitations and Scope
ThermoGate was evaluated only on passive-cooled ARM/GPU edge modules at 25 °C ambient; extreme ambient temperatures (>40 °C) or non-ViT CNN backbones are not yet validated. Calibration requires 60 s of per-device thermal profiling.
