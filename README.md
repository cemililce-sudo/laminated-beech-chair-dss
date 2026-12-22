# Laminated Beech Chair — 7-Layer Unified q-ROF Decision Support System (DSS)

An interactive, reproducible **Multi-Criteria Decision-Making (MCDM) Decision Support System** for determining the optimal shipping and assembly configuration of **laminated beech chairs** across four postponement strategies:

- **A1 — Fully Assembled:** Completed at the factory; highest transport volume and storage humidity exposure, zero customer effort.
- **A2 — Semi-Assembled (SKD):** Load-bearing frame glued/pressed at the factory; seat/backrest or leg sub-assembly completed by the customer in a few simple steps.
- **A3 — Ready-to-Assemble (RTA / Flat-Pack):** All components shipped flat; minimum transport volume, highest fastener-loosening risk and customer effort.
- **A4 — Flat-Pack + Regional Assembly:** Shipped flat on the long-haul leg and assembled locally by a third-party/regional service team.

---

## Key Methodological Contributions

1. **Unified Fuzzy Environment ($q$-ROFS):** Eliminates incompatible multi-fuzzy transitions by mapping all subjective (PLTS + Opinion-Dynamics CRP) and objective (ERP & domain sub-models) inputs into a single $q$-rung orthopair fuzzy space with automatic $q_{\min}$ calibration.
2. **Dual-Gate Rule Architecture:**
   - **Layer 1 (Pre-MCDM Feasibility Gate):** Eliminates structurally infeasible alternatives (e.g., non-disassemblable joints, missing regional assembly network, contractual constraints) *before* decision matrix normalization to prevent rank distortion.
   - **Layer 6 (Operational Policy Gate):** Enforces order-level constraints (minimum batch size, seasonal installation capacity, warehouse volume ceiling) with explainable fallback.
3. **Double-Counting-Free Domain Sub-Models (Layer 2):**
   - **2A. Four-Mechanism Wood Damage & Bayesian Learning:** Models delamination, moisture swelling/deformation, surface damage, and fastener loosening via a two-state expected cost formulation ($E[C_{\text{dam}}] = \sum_d P_d [\rho_d C_d^{\text{rep}} + (1-\rho_d) C_d^{\text{repl}}]$) updated with Beta-Binomial closed-loop feedback (Layer 7).
   - **2B. Conditional IKEA Effect:** Models customer assembly utility ($\Delta U_{\text{assembly}} = \gamma E (P_{\text{suc}} C_{\text{comp}}) - \delta E (1 - P_{\text{suc}} C_{\text{comp}})$), capturing the threshold where failed effort turns into dissatisfaction.
4. **Integrated Economic & Operational Mechanics:**
   - **Cost Pass-Through ($\alpha$ for Freight, $\beta$ for Technical Service / Installation):** Links logistics and service costs directly to Consumer Surplus ($C3.4$) without double counting.
   - **Multi-Unit Set Fatigue & Nested Packaging**, **Return-Box Disassembly Asymmetry**, **Climate/Storage Hygro-Fatigue Scaling**, **Channel Reputation Penalty (B2C vs. B2B)**, and a **2D Managerial Policy Map (Distance × Order Quantity)**.
5. **Hybrid Weighting & Diagnostic Robustness (Layers 4–5):**
   - Hierarchical $q$-ROF-BWM (exact linear programming with consistency ratio $CR$) + Guarded MEREC + Adaptive combination ($\lambda$).
   - Risk-profiled ranking: **$q$-ROF-CoCoSo** (Standard Mode) or **$q$-ROF-TODIM** (Loss-Averse Mode, $\theta$), cross-validated by **$q$-ROF-MARCOS** (Spearman $\rho$), $q/\lambda/\pm20\%$ perturbation, and Rank Reversal testing summarized in a **Decision Stability Index (DSI %)**.

---

## Project Structure

```text
laminated-beech-chair-dss/
├── app.py                              # Interactive Streamlit Web Application
├── requirements.txt                    # Python dependencies
├── .streamlit/config.toml              # Streamlit theme & upload settings
├── google_forms/
│   ├── customer_survey_builder.gs      # 1-click Google Apps Script (Customer Survey)
│   └── expert_survey_builder.gs        # 1-click Google Apps Script (Expert PLTS + BWM)
├── src/
│   ├── dss_engine.py                   # 7-layer unified q-ROF DSS calculation engine
│   ├── template_generator.py           # Synthetic Excel scenario & blank template builder
│   ├── visualizations.py               # 8 publication-grade (300 DPI) figures & dynamic flowchart
│   ├── reporting.py                    # 9-sheet Excel report & Markdown executive summary
│   ├── survey_module.py                # Customer survey importer & NNLS (gamma, delta) calibration
│   ├── expert_survey_module.py         # Expert Google Forms -> PLTS & Hierarchical BWM converter
│   └── factory_forms.py                # 4-department mini Excel forms & merger
└── data/                               # Ready-to-run synthetic Excel scenarios
```

---

## Quick Start (Local)

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploying Free on Streamlit Community Cloud

1. Push this repository to GitHub (Public or Private).
2. Sign in to [share.streamlit.io](https://share.streamlit.io) with GitHub.
3. Select this repository, branch `main`, and main file path `app.py`, then click **Deploy**.

---

## License

Released under the [MIT License](LICENSE).
