#!/usr/bin/env python3

# Debug script to test what content is being processed in the web interface

import os
import sys

# Add the current directory to Python path
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from app import app, db, Document

def debug_all_documents():
    """Debug all documents in the database to see their content"""
    with app.app_context():
        documents = Document.query.all()
        
        print(f"=== FOUND {len(documents)} DOCUMENTS IN DATABASE ===\n")
        
        for i, doc in enumerate(documents, 1):
            print(f"Document {i}:")
            print(f"  ID: {doc.id}")
            print(f"  Title: {doc.title}")
            print(f"  Filename: {doc.original_filename}")
            print(f"  Content length: {len(doc.content) if doc.content else 0} characters")
            
            if doc.content:
                # Check for table content
                lines = doc.content.split('\n')
                table_lines = []
                
                for line_num, line in enumerate(lines, 1):
                    line = line.strip()
                    if '|' in line and line.count('|') >= 2:
                        table_lines.append((line_num, line))
                
                if table_lines:
                    print(f"  FOUND {len(table_lines)} TABLE LINES:")
                    for line_num, line in table_lines[:10]:  # Show first 10
                        print(f"    Line {line_num}: '{line}'")
                    if len(table_lines) > 10:
                        print(f"    ... and {len(table_lines) - 10} more table lines")
                else:
                    print("  No table lines found")
                    
                # Show first few lines of content
                content_lines = doc.content.split('\n')[:5]
                print(f"  First 5 lines of content:")
                for i, line in enumerate(content_lines, 1):
                    print(f"    {i}: '{line.strip()}'")
            else:
                print("  No content")
            
            print("-" * 50)

def test_table_processing_on_all_docs():
    """Test table processing on all documents"""
    with app.app_context():
        # Define the functions locally since they're not exported
        def detect_table_line(line):
            """Detect if a line is part of a table structure"""
            # Skip lines that are clearly mathematical notation or function definitions
            if any(pattern in line for pattern in ['π(', 'θ(', '(a|s)', '(s|a)', 'Policy', 'Advantage', 'Value']):
                return False
            
            # Check for pipe-separated values (|) with proper table structure
            if '|' in line and line.count('|') >= 2:
                # Additional validation: check if it looks like a proper table row
                # Split by pipes and check if we have reasonable table cells
                parts = line.split('|')
                # Remove empty parts from start/end (common in markdown tables)
                parts = [part.strip() for part in parts if part.strip()]
                
                # Must have at least 2 meaningful parts for a table
                if len(parts) >= 2:
                    # Check if parts are reasonable table cell content (not too long)
                    # and don't contain mathematical expressions
                    valid_cells = 0
                    for part in parts:
                        # Skip if part contains mathematical notation
                        if any(math_char in part for math_char in ['π', 'θ', '=', '+', '-', '*', '/', '^']):
                            continue
                        # Skip if part is too long (likely not a table cell)
                        if len(part) > 100:
                            continue
                        valid_cells += 1
                    
                    # Only consider it a table if we have at least 2 valid cells
                    if valid_cells >= 2:
                        return True
            
            # Check for common table headers/patterns
            table_keywords = ['Type', 'Method', 'Goal', 'Example', 'Input Data', 'Output', 'Characteristic', 'Learning Type', 'Aspect']
            if any(keyword in line for keyword in table_keywords) and ('|' in line or '\t' in line):
                # Additional check: make sure it's not just mentioning these words in text
                if line.count('|') >= 2 or line.count('\t') >= 1:
                    return True
            
            return False

        def process_table(table_lines):
            """Process collected table lines into table format"""
            if len(table_lines) < 2:
                return None
                
            processed_rows = []
            for line in table_lines:
                if '|' in line:
                    cells = [cell.strip() for cell in line.split('|') if cell.strip()]
                    if cells:
                        # Filter out separator rows that contain only dashes, pipes, or whitespace
                        is_separator_row = True
                        for cell in cells:
                            cleaned_cell = cell.replace('-', '').replace('|', '').replace(' ', '').replace('\t', '')
                            if cleaned_cell:  # If there's any content left after removing separators
                                is_separator_row = False
                                break
                        
                        # Only add the row if it's not a separator row
                        if not is_separator_row:
                            processed_rows.append(cells)
                        else:
                            print(f"    FILTERED OUT separator row: {cells}")
            
            if len(processed_rows) >= 2:
                return processed_rows
            return None
        
        documents = Document.query.all()
        
        for doc in documents:
            if not doc.content:
                continue
                
            print(f"\n=== TESTING TABLE PROCESSING FOR: {doc.title} ===")
            
            lines = doc.content.split('\n')
            table_lines = []
            in_table = False
            
            for line in lines:
                line = line.strip()
                if detect_table_line(line):
                    table_lines.append(line)
                    in_table = True
                elif in_table and line == '':
                    if table_lines:
                        print(f"\nProcessing table with {len(table_lines)} lines:")
                        for i, table_line in enumerate(table_lines):
                            print(f"  {i+1}: '{table_line}'")
                        
                        processed_table = process_table(table_lines)
                        if processed_table:
                            print(f"\nProcessed table result ({len(processed_table)} rows):")
                            for i, row in enumerate(processed_table):
                                print(f"  Row {i+1}: {row}")
                        else:
                            print("\nNo processed table result")
                        
                        table_lines = []
                        in_table = False
                elif in_table:
                    table_lines.append(line)
            
            # Process any remaining table
            if table_lines:
                print(f"\nProcessing final table with {len(table_lines)} lines:")
                for i, table_line in enumerate(table_lines):
                    print(f"  {i+1}: '{table_line}'")
                
                processed_table = process_table(table_lines)
                if processed_table:
                    print(f"\nProcessed final table result ({len(processed_table)} rows):")
                    for i, row in enumerate(processed_table):
                        print(f"  Row {i+1}: {row}")
                else:
                    print("\nNo processed final table result")

if __name__ == '__main__':
    print("=== DEBUGGING ALL DOCUMENTS IN DATABASE ===")
    debug_all_documents()
    
    print("\n\n=== TESTING TABLE PROCESSING ON ALL DOCUMENTS ===")
    test_table_processing_on_all_docs()