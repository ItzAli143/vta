#!/usr/bin/env python3

# Debug script to test table processing logic

def detect_table_line(line):
    """Detect if a line is part of a table structure"""
    # Check for pipe-separated values (|)
    if '|' in line and line.count('|') >= 2:
        return True
    # Check for common table headers/patterns
    table_keywords = ['Type', 'Method', 'Goal', 'Example', 'Input Data', 'Output', 'Characteristic', 'Learning Type', 'Aspect']
    if any(keyword in line for keyword in table_keywords) and ('|' in line or '\t' in line):
        return True
    return False

def debug_process_table_line(line):
    """Debug version of the table line processing"""
    print(f"Processing line: '{line}'")
    print(f"Is table line: {detect_table_line(line)}")
    
    if '|' in line:
        # Split by pipe
        raw_cells = line.split('|')
        print(f"Raw cells after split: {raw_cells}")
        
        # Clean up cells
        cells = [cell.strip() for cell in raw_cells if cell.strip()]
        print(f"Cleaned cells (non-empty): {cells}")
        
        if cells:
            # Check if it's a separator row
            is_separator_row = True
            for cell in cells:
                cleaned_cell = cell.replace('-', '').replace('|', '').replace(' ', '').replace('\t', '')
                print(f"  Cell: '{cell}' -> Cleaned: '{cleaned_cell}' -> Empty: {not cleaned_cell}")
                if cleaned_cell:
                    is_separator_row = False
                    break
            
            print(f"Is separator row: {is_separator_row}")
            return not is_separator_row, cells
    
    return False, []

# Read the actual test content
print("=== READING ACTUAL TEST CONTENT ===\n")
try:
    with open('test_summary_content.txt', 'r', encoding='utf-8') as f:
        content = f.read()
    
    lines = content.split('\n')
    table_lines = []
    in_table = False
    
    print("Processing all lines to find table content:\n")
    
    for i, line in enumerate(lines):
        line = line.strip()
        if detect_table_line(line):
            print(f"Line {i+1} (TABLE): '{line}'")
            table_lines.append(line)
            in_table = True
        elif in_table and line == '':
            print(f"Line {i+1} (EMPTY - END TABLE)")
            in_table = False
            if table_lines:
                print(f"\n--- PROCESSING TABLE WITH {len(table_lines)} LINES ---")
                for j, table_line in enumerate(table_lines):
                    print(f"Table line {j+1}:")
                    should_include, cells = debug_process_table_line(table_line)
                    print(f"Should include: {should_include}")
                    print(f"Final cells: {cells}")
                    print("-" * 30)
                table_lines = []
                print("--- END TABLE PROCESSING ---\n")
        elif in_table:
            print(f"Line {i+1} (IN TABLE): '{line}'")
            table_lines.append(line)
    
    # Process any remaining table
    if table_lines:
        print(f"\n--- PROCESSING FINAL TABLE WITH {len(table_lines)} LINES ---")
        for j, table_line in enumerate(table_lines):
            print(f"Table line {j+1}:")
            should_include, cells = debug_process_table_line(table_line)
            print(f"Should include: {should_include}")
            print(f"Final cells: {cells}")
            print("-" * 30)
        print("--- END FINAL TABLE PROCESSING ---\n")

except Exception as e:
    print(f"Error reading file: {e}")

print("\n=== TESTING SPECIFIC SEPARATOR PATTERNS ===\n")

# Test with various separator patterns
test_lines = [
    "Learning Type | Input Data | Goal | Method | Example from Text",
    "--- | --- | --- | --- | ---",
    "| --- | --- | --- | --- |",
    "---|---|---|---|---",
    "Supervised Learning | Labeled data | Goal | Method | Example"
]

for i, line in enumerate(test_lines):
    print(f"Test line {i+1}:")
    should_include, cells = debug_process_table_line(line)
    print(f"Should include: {should_include}")
    print(f"Final cells: {cells}")
    print("-" * 50)