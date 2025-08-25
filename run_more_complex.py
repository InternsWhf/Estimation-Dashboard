import subprocess
import sys

def run_more_complex():
    """Run more_complex.py with predefined inputs"""
    
    # Prepare input string with all the required inputs
    # The flow is:
    # 1. Choose weight type (1 for net weight)
    # 2. Enter net weight (10)
    # 3. Confirm cut weight (y)
    # 4. Enter RM grade (4130)
    # 5. Enter section (100)
    # 6. Select RM rate option (1)
    # 7. Confirm RM rate (y)
    # 8. Confirm HT rate (Enter to continue)
    input_string = """1
10
y
4130
100
1
y

"""
    
    try:
        # Run the more_complex.py script with the input
        result = subprocess.run(
            [sys.executable, 'more_complex.py'],
            input=input_string,
            text=True,
            capture_output=True,
            timeout=60  # 60 second timeout
        )
        
        print("=== STDOUT ===")
        print(result.stdout)
        
        if result.stderr:
            print("=== STDERR ===")
            print(result.stderr)
        
        print(f"Return code: {result.returncode}")
        
        if result.returncode == 0:
            print("\nScript completed successfully!")
        else:
            print("\nScript failed!")
            
    except subprocess.TimeoutExpired:
        print("Script timed out after 60 seconds")
    except Exception as e:
        print(f"Error running script: {e}")

if __name__ == "__main__":
    run_more_complex() 