#!/usr/bin/env python3
"""
Quick verification script to confirm MCQ quiz PDFs do not show correct answers.
This does NOT touch application code or routes; it only mirrors the cleaning
logic used in teacher PDF generation to produce a sample PDF locally.
"""

import io
import re
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import inch


def clean_quiz_content(raw_content: str) -> list[str]:
    """Mirror the teacher PDF cleaning to remove answers for MCQs."""
    content_lines = raw_content.split('\n')
    processed_content = []
    skip_document_section = False

    for line in content_lines:
        line = line.strip()
        if not line:
            continue

        # Document content block filtering
        if 'document content' in line.lower() and ('to base' in line.lower() or ':' in line):
            skip_document_section = True
            continue

        if skip_document_section and ('teacher' in line.lower() or 'instructions:' in line.lower() or line.startswith('Question')):
            skip_document_section = False

        if skip_document_section:
            continue

        # Skip explicit correct answer lines (standalone), but do NOT skip MCQ options
        if re.match(r'(?i)^\s*(correct\s*answer|answer)\s*[:\-–]\s*[A-D]\b', line):
            print(f"SKIP ANSWER LINE: {line}")
            continue

        # Skip descriptive phrases/headers
        skip_phrases = [
            'this document describes',
            'according to document',
            'this quiz contains',
            'please answer',
            'instructions:',
            'note:',
            'based on the provided document',
            'from the uploaded material',
            'mcq questions (questions',
            'theoretical questions (questions',
            'mcq questions:',
            'theoretical questions:',
            'strict instructions:',
            'format requirements',
            'critical:',
            'important:',
            "document content:",
            "teacher's specific instructions:",
        ]
        if any(phrase in line.lower() for phrase in skip_phrases):
            continue

        # Remove inline answer markers from MCQ lines
        cleaned_line = line
        cleaned_line = re.sub(r'(?i)\b(correct\s*answer|answer)\s*[:\-–]?\s*[A-D]\b.*$', '', cleaned_line)
        cleaned_line = re.sub(r'(?i)\s*\((?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\)\s*$', '', cleaned_line)
        cleaned_line = re.sub(r'(?i)\s*\[(?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\]\s*$', '', cleaned_line)
        # Clean trailing artifacts left by removal
        cleaned_line = re.sub(r'\s*[\(\[]\s*$', '', cleaned_line)
        cleaned_line = re.sub(r'\s*[:\-–]\s*$', '', cleaned_line)
        cleaned_line = re.sub(r'(?i)\s*(?:-\s*correct\s*answer|—\s*correct\s*answer|\s*correct)\s*$', '', cleaned_line)
        cleaned_line = re.sub(r'\*+(.*?)\*+', r'\1', cleaned_line)  # strip markdown asterisks
        cleaned_line = cleaned_line.strip()
        if cleaned_line:
            processed_content.append(cleaned_line)

    return processed_content


def build_pdf(processed_content: list[str], output_path: str):
    styles = getSampleStyleSheet()
    story = []

    header_style = ParagraphStyle(
        'HeaderStyle', parent=styles['Title'], fontSize=18, alignment=1, spaceAfter=10
    )
    question_style = ParagraphStyle(
        'QuestionStyle', parent=styles['Normal'], fontSize=12, spaceAfter=12, leading=16
    )

    story.append(Paragraph('<b>MCQ PDF Cleaning Verification</b>', header_style))
    story.append(Spacer(1, 12))

    i = 0
    while i < len(processed_content):
        line = processed_content[i]
        if re.match(r'^(Question\s+\d+|Q\d+|\d+\.)', line, re.IGNORECASE):
            story.append(Paragraph(line, question_style))
            # collect up to four MCQ options directly below
            mcq_options = []
            j = i + 1
            while j < len(processed_content) and j < i + 5:
                next_line = processed_content[j].strip()
                if re.match(r'^[A-D]\)', next_line):
                    mcq_options.append(next_line)
                    j += 1
                else:
                    break
            if mcq_options:
                table_data = []
                for k in range(0, len(mcq_options), 2):
                    row = [mcq_options[k] if k < len(mcq_options) else ""]
                    row.append(mcq_options[k + 1] if (k + 1) < len(mcq_options) else "")
                    table_data.append(row)
                options_table = Table(table_data, colWidths=[3.2 * inch, 3.2 * inch])
                options_table.setStyle(TableStyle([
                    ('FONTSIZE', (0, 0), (-1, -1), 10),
                    ('LEFTPADDING', (0, 0), (-1, -1), 18),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 18),
                    ('TOPPADDING', (0, 0), (-1, -1), 6),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                    ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#e2e8f0')),
                ]))
                story.append(options_table)
                i = j - 1
            story.append(Spacer(1, 10))
        else:
            # Non-option lines that are not questions are included as text
            if not re.match(r'^[A-D]\)', line):
                story.append(Paragraph(line, styles['Normal']))
        i += 1

    doc = SimpleDocTemplate(output_path, pagesize=letter, topMargin=40, bottomMargin=40, leftMargin=40, rightMargin=40)
    doc.build(story)


if __name__ == '__main__':
    # Sample raw content with various answer markers to validate removal
    raw = '''
Question 1: According to the document, the Actor-Critic algorithm is described as what type of method? [Marks: 01]
A) Hybrid
B) Value-Based
C) Policy-Based
D) Reinforce Algorithm
Correct Answer: A

Question 2: Choose the best descriptor for stochastic gradient descent. [Marks: 01]
A) Second-order method
B) First-order method (Correct Answer: B)
C) Meta-heuristic
D) Closed-form solver

Question 3: Which component updates the policy? [Marks: 01]
A) Critic [Correct Answer: A]
B) Actor
C) Environment
D) Replay Buffer
Answer: A
'''

    processed = clean_quiz_content(raw)
    print('\nProcessed lines:')
    for ln in processed:
        print(ln)

    out_path = 'sample_mcq_quiz.pdf'
    build_pdf(processed, out_path)
    print(f"\nCreated: {out_path} (answers removed from questions and options)")