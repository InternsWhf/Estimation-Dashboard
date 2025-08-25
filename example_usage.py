from backend.comprehensive_estimator import ComprehensiveEstimator

def example_usage():
    """Example usage of the comprehensive estimator with different parameters"""
    
    # Initialize the estimator
    estimator = ComprehensiveEstimator('input_data.xlsx')
    
    print("=== COMPREHENSIVE ESTIMATOR - EXAMPLE USAGE ===\n")
    
    # Example 1: Default parameters (Carbon Steel, 4130, NQT, Ingot)
    print("Example 1: Default Parameters (Carbon Steel, 4130, NQT, Ingot)")
    print("-" * 60)
    results1 = estimator.calculate_all_formulas()
    print(f"Unit Cost: Rs. {results1['Unit_Cost']}")
    print(f"RFQ Value per Year: Rs. {results1['RFQ_Value_per_Year']:,.2f}")
    print(f"Profit per Year: Rs. {results1['Profit_per_Year']:,.2f}")
    print()
    
    # Example 2: Stainless Steel with different HT process
    print("Example 2: Stainless Steel with SA Heat Treatment")
    print("-" * 60)
    results2 = estimator.calculate_all_formulas(
        rm_grade='F316', 
        ht_process='SA', 
        rm_type='Ingot', 
        material_type='SS Steel'
    )
    print(f"Unit Cost: Rs. {results2['Unit_Cost']}")
    print(f"RFQ Value per Year: Rs. {results2['RFQ_Value_per_Year']:,.2f}")
    print(f"Profit per Year: Rs. {results2['Profit_per_Year']:,.2f}")
    print()
    
    # Example 3: Alloy Steel with AQT Heat Treatment
    print("Example 3: Alloy Steel (EN24) with AQT Heat Treatment")
    print("-" * 60)
    results3 = estimator.calculate_all_formulas(
        rm_grade='EN24', 
        ht_process='AQT', 
        rm_type='Ingot', 
        material_type='Alloy Steel'
    )
    print(f"Unit Cost: Rs. {results3['Unit_Cost']}")
    print(f"RFQ Value per Year: Rs. {results3['RFQ_Value_per_Year']:,.2f}")
    print(f"Profit per Year: Rs. {results3['Profit_per_Year']:,.2f}")
    print()
    
    # Example 4: 4140 Steel with Forged Ingot
    print("Example 4: 4140 Steel with Forged Ingot")
    print("-" * 60)
    results4 = estimator.calculate_all_formulas(
        rm_grade='4140', 
        ht_process='NQT', 
        rm_type='Ingot Forged', 
        material_type='Alloy Steel'
    )
    print(f"Unit Cost: Rs. {results4['Unit_Cost']}")
    print(f"RFQ Value per Year: Rs. {results4['RFQ_Value_per_Year']:,.2f}")
    print(f"Profit per Year: Rs. {results4['Profit_per_Year']:,.2f}")
    print()
    
    # Comparison table
    print("=== COMPARISON TABLE ===")
    print("-" * 80)
    print(f"{'Material':<20} {'HT Process':<12} {'Unit Cost':<12} {'RFQ Value/Year':<15} {'Profit/Year':<15}")
    print("-" * 80)
    
    examples = [
        ("4130 Carbon Steel", "NQT", results1),
        ("F316 SS Steel", "SA", results2),
        ("EN24 Alloy Steel", "AQT", results3),
        ("4140 Forged", "NQT", results4)
    ]
    
    for material, ht, results in examples:
        print(f"{material:<20} {ht:<12} Rs.{results['Unit_Cost']:<11} Rs.{results['RFQ_Value_per_Year']:>12,.0f} Rs.{results['Profit_per_Year']:>12,.0f}")
    
    print("\n✅ All calculations completed successfully!")
    
    return [results1, results2, results3, results4]

if __name__ == "__main__":
    example_usage() 



