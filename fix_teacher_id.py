#!/usr/bin/env python3
"""
Migration script to fix teacher_id field in existing Quiz records.
This script updates quizzes where teacher_id is NULL by setting it to the created_by value.
"""

import sqlite3
import os
from datetime import datetime

def fix_teacher_id():
    """Fix teacher_id field in existing Quiz records"""
    
    # Database path
    db_path = os.path.join('instance', 'virtual_teaching_assistant.db')
    
    if not os.path.exists(db_path):
        print(f"Database not found at {db_path}")
        return False
    
    try:
        # Connect to database
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        
        # First, let's check the current state
        print("Checking current state of Quiz table...")
        cursor.execute("""
            SELECT id, title, created_by, teacher_id 
            FROM quiz 
            ORDER BY id
        """)
        
        quizzes = cursor.fetchall()
        print(f"Found {len(quizzes)} quizzes in database:")
        print("ID | Title | Created By | Teacher ID")
        print("-" * 50)
        
        null_teacher_id_count = 0
        for quiz in quizzes:
            quiz_id, title, created_by, teacher_id = quiz
            teacher_id_display = teacher_id if teacher_id is not None else "NULL"
            created_by_str = str(created_by) if created_by is not None else "NULL"
            print(f"{quiz_id:2d} | {title[:20]:20s} | {created_by_str:10s} | {teacher_id_display}")
            if teacher_id is None:
                null_teacher_id_count += 1
        
        print(f"\nFound {null_teacher_id_count} quizzes with NULL teacher_id")
        
        if null_teacher_id_count == 0:
            print("No quizzes need to be updated!")
            return True
        
        # Update quizzes where teacher_id is NULL
        print(f"\nUpdating {null_teacher_id_count} quizzes...")
        
        cursor.execute("""
            UPDATE quiz 
            SET teacher_id = created_by 
            WHERE teacher_id IS NULL AND created_by IS NOT NULL
        """)
        
        updated_count = cursor.rowcount
        print(f"Updated {updated_count} quiz records")
        
        # Commit the changes
        conn.commit()
        
        # Verify the update
        print("\nVerifying updates...")
        cursor.execute("""
            SELECT id, title, created_by, teacher_id 
            FROM quiz 
            WHERE teacher_id IS NULL
        """)
        
        remaining_null = cursor.fetchall()
        if remaining_null:
            print(f"Warning: {len(remaining_null)} quizzes still have NULL teacher_id:")
            for quiz in remaining_null:
                print(f"  Quiz ID {quiz[0]}: {quiz[1]} (created_by: {quiz[2]})")
        else:
            print("✓ All quizzes now have valid teacher_id values!")
        
        # Show final state
        print("\nFinal state of Quiz table:")
        cursor.execute("""
            SELECT id, title, created_by, teacher_id 
            FROM quiz 
            ORDER BY id
        """)
        
        final_quizzes = cursor.fetchall()
        print("ID | Title | Created By | Teacher ID")
        print("-" * 50)
        
        for quiz in final_quizzes:
            quiz_id, title, created_by, teacher_id = quiz
            teacher_id_display = teacher_id if teacher_id is not None else "NULL"
            created_by_str = str(created_by) if created_by is not None else "NULL"
            print(f"{quiz_id:2d} | {title[:20]:20s} | {created_by_str:10s} | {teacher_id_display}")
        
        return True
        
    except sqlite3.Error as e:
        print(f"Database error: {e}")
        return False
    except Exception as e:
        print(f"Error: {e}")
        return False
    finally:
        if conn:
            conn.close()

if __name__ == "__main__":
    print("=" * 60)
    print("Quiz Teacher ID Migration Script")
    print("=" * 60)
    print(f"Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()
    
    success = fix_teacher_id()
    
    print()
    print("=" * 60)
    if success:
        print("Migration completed successfully!")
    else:
        print("Migration failed!")
    print(f"Finished at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)