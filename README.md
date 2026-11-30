[English](README.md) | [Español](README.es.md)

# POS Reconciliation & Closed-Loop Visual RPA (`pos-reconciliation-rpa`)

Automated multi-branch payment reconciliation engine and closed-loop visual RPA liquidator for reconciling **Mercado Pago** (QR & Point terminals) against a legacy desktop ERP (**Debo**) without a native API or bulk-import interface.

---

## 1. Context & Problem
Every month, accounting staff had to reconcile thousands of electronic POS and QR settlements per branch (up to ~3,800 transactions per branch/month) against the local ERP ledger, and then manually filter, verify, and check each matching coupon one-by-one inside the remote desktop ERP window.

- **Bottleneck:** Doing this reconciliation and manual coupon selection took **3 to 4 full working days (24–32 hours/month)** and was highly vulnerable to human error (duplicate amounts on the same date, accidental deselection of already-checked rows, or cross-branch terminal mix-ups).
- **Constraint:** The target ERP ran inside a remote desktop session (**RustDesk**) with no REST API, database write access, or batch selection feature.

---

## 2. Solution & Implementation
The pipeline splits the problem into two deterministic, auditable phases:

1. **4-Pass Cascade Reconciliation (`automatizar_debo.py`, `conciliar_sucursal.py`, `procesador_mp.py`):**
   - Filters `approved` settlement rows strictly by branch **Point terminal serial IDs** and **QR box prefixes/suffixes**.
   - Executes a strict 1-to-1 matching cascade (`MotorConciliacion`):
     - **Pass 0:** Explicit coupon ID match (prefix + suffix digits from operation ID) within ±2 days and ±\$2.05 tolerance.
     - **Pass 1:** Exact date/amount match (±\$0.05) with greedy tie-breaking by smallest timestamp delta.
     - **Pass 2:** Near-date match (up to 15 days) enforcing month-end cutoff rules (`01:59 AM` spillover boundary) and strict temporal causality (`t_system >= t_mp - 60s`).
     - **Pass 3:** Cross-card rescue for coupons miskeyed under another card code.
   - Generates color-coded Excel audit workbooks (`marcar_sistema.py`, `marcar_liquidacion_banco.py`) guaranteeing `Matched + Unmatched == Gross Total`.

2. **Closed-Loop Visual RPA (`liquidar_debo.py`):**
   - Focuses the remote **Debo / RustDesk** window, inputs each 8-digit zero-padded coupon (`zfill(8)`), and waits for visual screen stability (frame pixel variance < `0.5%`).
   - Performs **triple verification** (Coupon ID, normalized Date, exact Amount) before selecting a row.
   - Optically checks the green selection tick (`SEL` column RGB threshold) before and after pressing Enter to prevent accidental deselection.
   - Crops the live `Total Seleccionado` UI box and parses it via **RapidOCR** (`rapidocr_onnxruntime` + `opencv-python`) to verify the exact running-total delta.
   - Records every confirmed row in an **MD5-anchored composite-key JSON checkpoint** for crash-safe resumption, supports `ANALISIS` / `DRY_RUN` / `PILOTO` / `EJECUCION` modes, and includes a `SPACE` emergency stop.

- **Stack:** Python 3.10+, `pandas`, `openpyxl`, `numpy`, `opencv-python`, `rapidocr-onnxruntime`, `pyautogui`, `unittest`.

---

## 3. Impact & Results
- **Time Saved:** Reduced a **3–4 working day (24–32 hours/month)** manual reconciliation and clicking process down to an automated reconciliation run + unattended visual RPA batch execution.
- **Scale & Accuracy:** Verified on **3,792 approved coupons** in a single monthly branch run with **100% cent-level balance verification** against the ERP's live `Total Seleccionado` counter.
- **Reliability:** Covered by **19 automated unit tests** (`11` reconciliation cascade acceptance tests + `8` RPA safety/checkpoint/optical-detection tests).

---

## 4. How to Use

### Project Structure
```text
pos-reconciliation-rpa/
├── automatizar_debo.py          # 4-pass reconciliation engine & CLI
├── liquidar_debo.py             # Closed-loop visual RPA over RustDesk
├── conciliar_sucursal.py        # Single-branch MP vs ERP reconciliation
├── procesador_mp.py             # Raw MP report splitter by Point/QR IDs
├── marcar_sistema.py            # Excel color-coding & audit output
├── marcar_liquidacion_banco.py  # Bank settlement cross-marking helper
├── tests/
│   ├── test_suite_conciliacion.py
│   └── test_suite_liquidador.py
├── sample_data/
│   └── generate_sample_data.py  # Generates synthetic anonymized inputs
├── requirements.txt
└── .gitignore
```

### Installation & Demo Run
```bash
pip install -r requirements.txt

# 1. Generate anonymized sample Excel files
python sample_data/generate_sample_data.py

# 2. Run all 19 unit tests
python -m unittest discover -s tests -p "test_suite_*.py" -v

# 3. Run reconciliation in dry analysis mode on sample data
python automatizar_debo.py --estacion branch_a --mes agosto --modo ANALISIS \
  --mp_file sample_data/mp_sample.xlsx --sys_file sample_data/sample_sistema.xlsx

# 4. Validate RPA queue parsing without touching the screen
python liquidar_debo.py --archivo_excel sample_data/sample_sistema_marcado.xlsx --modo ANALISIS
```
