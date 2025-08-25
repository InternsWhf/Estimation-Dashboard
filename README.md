# Comprehensive Manufacturing Cost Estimator

This project provides a comprehensive manufacturing cost estimation system for forging operations, calculating all costs from raw material to final pricing including annual projections.

## Features

### 📊 **Complete Cost Calculation**
- **30+ Formulas** covering all aspects of manufacturing cost estimation
- **Multi-sheet Excel integration** - reads from multiple tabs in input_data.xlsx
- **Dynamic rate lookup** based on material grade, heat treatment, and type
- **Annual projections** for RFQ values, raw material costs, and profits

### 🏭 **Manufacturing Process Coverage**
- Raw Material Cost (RM Cost)
- Flash and Scrap Calculations
- Forging Conversion Costs
- Heat Treatment (HT) Costs
- Magnetic Particle Inspection (MPI/SB/GR) Costs
- Cutting Costs
- Testing and Quality Control
- Freight and Logistics

### 💰 **Financial Analysis**
- Unit Cost Calculations
- Pricing per Piece and per kg
- Profit Margins and Markups
- Working Capital Interest (WCI/ICC)
- Rejection and Sacrificial Forging Costs
- Annual Revenue Projections

## File Structure

```
Estimation-CDF/
├── input_data.xlsx              # Multi-tab Excel file with all input data
│   ├── DRAWING INPUT            # Main input parameters
│   ├── RM COST                  # Raw material cost rates
│   ├── HT COST                  # Heat treatment cost rates
│   ├── CUTTING COST             # Cutting operation rates
│   ├── DIE MATRL COST           # Die material costs
│   ├── DIE FACTOR               # Die factor parameters
│   ├── CYCLE TIME               # Production cycle times
│   └── SHIFT COST               # Shift-based cost structure
├── comprehensive_estimator.py   # Main estimation engine
├── example_usage.py             # Usage examples and comparisons
├── estimator.py                 # Original simple estimator
└── README.md                    # This documentation
```

## Installation & Setup

1. **Prerequisites**
   ```bash
   pip install pandas numpy openpyxl
   ```

2. **Input Data Setup**
   - Ensure `input_data.xlsx` contains all required sheets
   - Update rates and parameters in respective tabs as needed

## Usage

### Basic Usage

```python
from comprehensive_estimator import ComprehensiveEstimator

# Initialize estimator
estimator = ComprehensiveEstimator('input_data.xlsx')

# Calculate with default parameters
results = estimator.calculate_all_formulas()

# Access specific results
print(f"Unit Cost: Rs. {results['Unit_Cost']}")
print(f"RFQ Value per Year: Rs. {results['RFQ_Value_per_Year']:,.2f}")
```

### Advanced Usage with Custom Parameters

```python
# Calculate for specific material and process
results = estimator.calculate_all_formulas(
    rm_grade='F316',           # Material grade
    ht_process='SA',           # Heat treatment process
    rm_type='Ingot',           # Raw material type
    material_type='SS Steel'   # Material category
)
```

### Run Examples

```bash
# Run comprehensive calculation
python comprehensive_estimator.py

# Run example scenarios
python example_usage.py
```

## Available Formulas

### 1. **Basic Calculations**
- **Yield** = (Net wt / Cut wt)
- **Input wt** = (Cut wt × Input factor) + Cut wt
- **Shift tons** = (WHF shift MOQ × Cut wt) / 1000
- **No. of pieces in one lot** = 3000 / Net wt

### 2. **Cost Components**
- **RM Cost** = Input wt × RM Rate
- **Flash** = (Input wt – Net wt) × 0.8 × Flash scrap rate
- **Net RM Cost** = RM Cost – Flash
- **Cutting** = (Section²) / (625.16 × 0.9)
- **Forging Conversion Cost** = Cut wt × Conversion rate
- **HT Cost** = Net wt × HT rate
- **MPI/SB/GR Cost** = MPI/SB/GR Rate × Net wt

### 3. **Total Costs**
- **Total Cost** = Net RM Cost + Cutting + Forging + HT + MPI/SB/GR + Cold Coin + Other Testing + TPI
- **Profit** = Profit % × Total
- **Forge Shop Total** = Total + Profit
- **WCI/ICC** = Forge Shop Total × 3%
- **Rejection on RM & Conversion** = Forge Shop Total × 1%
- **Sacrificial Forging Cost** = Total × 1%

### 4. **Pricing**
- **Unit Cost** = Cost per piece + Freight charges
- **Price per Piece** = Unit Cost / (1 - 1%)
- **Price per kg on Supply Wt** = Price per Piece / Net wt
- **Price per kg** = Forge Shop Total / cut wt

### 5. **Annual Projections**
- **RFQ Value per Year** = Unit cost × Customer RFQ qty per Annual
- **RM per Year** = Net RM cost × customer RFQ qty per annual
- **Conv per Year** = Forging Conv. Cost × customer RFQ qty per annual
- **Scrap per Year** = Flash × customer RFQ qty per annual
- **Profit per Year** = Profit × customer RFQ qty
- **No of shift per year** = customer RFQ qty per annum / WHF shift MOQ

## Input Data Requirements

### DRAWING INPUT Sheet
- Net Wt (kg)
- Cut Wt (kg)
- Input Wt (kg)
- RM Rate (Rs/kg)
- Flash Scrap Rate (%)
- Forging Conv Rate (Rs/kg)
- HT Rate (Rs/kg)
- Freight Rate (Rs/kg)
- Unit Cost (Rs)
- Customer RFQ qty per Annual

### RM COST Sheet
- RM Grade (e.g., 4130, 4140, F316)
- HT Process (e.g., NQT, SA, AQT)
- RM Type (e.g., Ingot, Ingot Rolled, Ingot Forged)
- Rate (Rs/kg)

### HT COST Sheet
- Heat Treatment Type
- HT Process
- Rate (Rs/kg)

### CUTTING COST Sheet
- Material Type (Carbon Steel/Alloy Steel, SS Steel/Duplex)
- Inhouse Rate
- Outsource Rate

## Output Files

- **comprehensive_output.xlsx** - Complete calculation results
- **output_data.xlsx** - Original simple estimator output

## Example Results

```
=== COMPREHENSIVE ESTIMATION RESULTS ===

--- Basic Calculations ---
Yield: 0.833
Input_wt_calculated: 3.2
Shift_tons: 0.15
No_of_pieces_in_one_lot: 1200

--- Cost Components ---
RM_Cost: 272.0
Flash: 25.2
Net_RM_Cost: 246.8
Cutting: 1.11
Forging_Conversion_Cost: 36.0
HT_Cost: 75.0
MPISBGR_Cost: 90.0

--- Pricing ---
Unit_Cost: 557.0
Price_per_Piece: 562.63
RFQ_Value_per_Year: 2,785,000.0
```

## Customization

### Adding New Materials
1. Add new material grades to the RM COST sheet
2. Add corresponding heat treatment processes to HT COST sheet
3. Update cutting rates in CUTTING COST sheet if needed

### Modifying Default Values
Edit the `set_default_values()` method in `comprehensive_estimator.py` to change:
- Profit percentages
- Rejection rates
- Testing charges
- Section dimensions
- Other default parameters

## Support

For questions or issues:
1. Check that all required Excel sheets are present
2. Verify input data format matches expected structure
3. Ensure all required parameters are provided

## License

This project is designed for internal manufacturing cost estimation use. 