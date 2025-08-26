Perfect 👍 thanks for sharing the draft. Based on all the features, fixes, and updates we discussed for your **Manufacturing Cost Estimator**, here’s a **clean and updated `README.md`**:

---

# ⚙️ Comprehensive Manufacturing Cost Estimator

This project provides a **full-stack cost estimation system** for forging operations, calculating all costs from raw material to final pricing with annual projections and interactive UI history management.

---

## ✨ Features

### 📊 **Complete Cost Calculation**

* **35+ formulas** covering all aspects of manufacturing cost estimation
* Automatic **yield, weight, and shift calculations**
* Dynamic **rate lookup** based on material grade, raw material type, and heat treatment
* **Annual projections** for RFQ values, costs, and profits
* **Shift Adjustment Cost**: newly added formula

  $$
  \text{Shift Adjustment Cost} = \frac{(WHF\ Shift\ MOQ - Customer\ Batch\ Qty)}{Shift\ Conversion}
  $$

### 🏭 **Manufacturing Process Coverage**

* Raw Material (RM) Cost
* Flash & Scrap Calculations
* Cutting Operations
* Forging Conversion Costs
* Heat Treatment (HT)
* MPI / SB / GR Inspection
* Packaging & Freight
* Rejections, WCI/ICC, and Die Factor

### 💰 **Financial Analysis**

* Unit Cost with **currency conversion (₹, \$, €, £)**
* Pricing per Piece and Annual RFQ Value
* Profit / WCI / ICC % (customizable dropdown: 5%, 7%, 8%, 10% etc.)
* Annual revenue projections
* Gross Profit and one-time Forging Development Costs

### 🖥️ **User Interface (Dashboard)**

* Input form for **drawing and costing parameters**
* Result section with **all calculated outputs neatly displayed**
* **History panel**:

  * Saves every calculation automatically (even after reset/close)
  * Allows viewing, deleting, and re-downloading past calculations
  * Download selected or all results as **Excel/CSV** (clean, no duplicates)
  * Excludes unwanted fields (`WCI/ICC` and `Section`) from Excel exports

---

## 📂 File Structure

```
Estimator/
├── backend/
│   ├── app.py                   # Flask backend server
│   ├── formulas.py              # Core formula logic
│   ├── history_manager.py       # Save, load, delete, export history
│   └── static/ & templates/     # Frontend (HTML, CSS, JS)
├── input_data.xlsx              # Master Excel (multi-tab inputs)
│   ├── DRAWING INPUT
│   ├── RM COST
│   ├── HT COST
│   ├── CUTTING COST
│   ├── DIE MATRL COST
│   ├── DIE FACTOR
│   ├── CYCLE TIME
│   └── SHIFT COST
├── requirements.txt             # Python dependencies
└── README.md                    # Documentation
```

---

## ⚡ Installation & Setup

1. Clone the repo:

   ```bash
   git clone https://github.com/YashCanDoAnything/Estimation_Sheet.git
   cd Estimation_Sheet/backend
   ```

2. Create a virtual environment and install dependencies:

   ```bash
   python -m venv .venv
   .venv\Scripts\activate   # On Windows
   pip install -r requirements.txt
   ```

3. Run the server:

   ```bash
   python app.py
   ```

4. Open in browser:

   ```
   http://127.0.0.1:5000
   ```

---

## 🔢 Available Formulas

### Weights & Capacity

* **Cut Weight (kg)** = Net Wt ÷ Yield
* **Input Weight (kg)** = Cut Wt × 1.05
* **WHF Shift MOQ (pcs)** = 21600 ÷ Cycle Time
* **Shift Tons (tons/shift)** = ((21600 ÷ Cycle Time) × Cut Wt) ÷ 1000
* **No. of pieces in one lot** = (6 × 60 × 60) ÷ Cycle Time
* **Batch qty Wt.** = Customer Batch Qty × Cut Wt
* **Annual Tons** = (RFQ Qty × Cut Wt) ÷ 1000

### Raw Material & Scrap

* **RM Cost (Rs/pc)** = Input Wt × RM Rate
* **Flash Rs/Pc** = (Input Wt – Net Wt) × 0.8 × Flash Scrap Rate
* **Net RM Cost** = RM Cost – Flash

### Process Costs

* **Cutting (Rs/pc)** = Cut Wt × Cutting Rate
* **Forging Conversion Cost** = Cut Wt × Conv Rate
* **HT Cost** = Net Wt × HT Rate
* **MPI/SB/GR Cost** = Net Wt × MPI/SB/GR Rate

### Totals & Profit

* **Total Cost** = Net RM Cost + Cutting + Forging Conv + HT + MPI/SB/GR
* **Profit /WCI/ICC %** = Configurable (5%, 7%, 8%, 10%, etc.)
* **Profit (on Total)** = % × Total
* **Forge Shop Total** = Total + Profit
* **Rejection (RM + Conv)** = Forge Shop Total × Rejection Rate
* **Gross Profit** = Price per Piece – (RM + Conv + HT + Freight + Pkg)

### Packaging & Freight

* **Pkg Cost/Pc** = Net Wt × Pkg Rate (if enabled)
* **Freight Rs/Pc** = Net Wt × Freight Rate

### Pricing

* **Unit Cost** = Forge Shop Total + Rejection + Packaging + Freight
* **Unit Cost (with currency)** = Converted to ₹ / \$ / € / £
* **Price per Piece** = Unit Cost

### Annual Projections

* **RFQ Value / Year** = Unit Cost × RFQ Qty
* **RM / Year** = Net RM Cost × RFQ Qty
* **Conversion / Year** = Forging Conv Cost × RFQ Qty
* **Scrap / Year** = Flash × RFQ Qty
* **Heat Treatment / Year** = HT Cost × RFQ Qty
* **Profit / Year** = Profit × RFQ Qty
* **Forging Development Cost** = Die + Sizing + Tooling + Samples

---

## 📜 Example Usage (Python Mode)

```python
from formulas import calculate_all

results = calculate_all({
    "net_wt": 28.35,
    "yield": 0.8,
    "cycle_time": 60,
    "rm_rate": 85,
    "ht_rate": 6,
    "profit_percent": 0.1,
    "rfq_qty_annual": 2000
})

print(f"Unit Cost: ₹{results['unit_cost']:.2f}")
print(f"RFQ Value/Year: ₹{results['rfq_value_year']:.2f}")
```

---

## 📊 History & Exports

* Every calculation is **auto-saved** in local history (DB/JSON).
* View, delete, or re-open past results in the **History Panel**.
* Download selected or all history as **Excel / CSV**.
* Exports exclude unwanted fields (`WCI/ICC`, `Section`).
* Prevents duplicate rows in history files.

---

## ✅ Example UI Flow

1. Enter input data (Customer, Drawing, Qty, etc.)
2. Click **Calculate** → outputs appear
3. Results are **auto-saved** in history
4. Access history → View, Delete, or Download

---

## 🛠️ Customization

* Add new profit percentages in dropdown via `app.py`
* Configure new material/HT rates in `input_data.xlsx`
* Update formulas easily in `formulas.py`

---

## 📜 License

This project is designed for **internal manufacturing estimation** use.

