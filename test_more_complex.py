import sys
import io
from unittest.mock import patch

# Import the functions from more_complex
from backend.more_complex import *

def test_more_complex():
    """Test the more_complex.py script with predefined inputs"""
    
    # Prepare input string with all the required inputs
    input_string = """1
10
y
2
y
1
y
"""
    
    # Capture output
    output = io.StringIO()
    
    try:
        with patch('builtins.input', side_effect=input_string.split('\n')[:-1]), \
             patch('sys.stdout', output):
            
            # Load data
            filepath = "input_data.xlsx"
            print("Loading data from Excel file...")
            data = load_inputs(filepath)
            rm_cost_data = load_rm_cost_data(filepath)
            ht_rates_data = load_ht_rates_data(filepath)
            
            # Get user inputs (will use our predefined inputs)
            net_wt, cut_wt, input_wt = get_user_inputs()
            rm_grade = get_rm_grade_input(rm_cost_data)
            section = get_section_input()
            
            print(f"\nInput Summary:")
            print(f"Net Wt: {net_wt} kg")
            print(f"Cut Wt: {cut_wt} kg") 
            print(f"Input Wt: {input_wt:.2f} kg (calculated)")
            print(f"RM Grade: {rm_grade}")
            print(f"Section: {section}")
            
            # Run calculations
            results = run_thirty_one_calculations(data, rm_cost_data, ht_rates_data, net_wt, cut_wt, input_wt, rm_grade, section)
            
            if results:
                print("\n=== FIRST 31 FORMULAE RESULTS ===")
                print("-" * 40)
                
                for key, value in results.items():
                    print(f"{key}: {value}")

                # Export to Excel
                export_to_excel(results, "thirty_one_formulae_output.xlsx")
                print("\n✅ Output saved to 'thirty_one_formulae_output.xlsx'")
            else:
                print("\n❌ Calculation failed. Please check your inputs and try again.")
                
    except Exception as e:
        print(f"Error occurred: {e}")
        return False
    
    # Print the captured output
    print("=== SCRIPT OUTPUT ===")
    print(output.getvalue())
    
    return True

if __name__ == "__main__":
    success = test_more_complex()
    if success:
        print("\n✅ Test completed successfully!")
    else:
        print("\n❌ Test failed!") 