from flask import Flask, request, jsonify, session, render_template, redirect, url_for, flash, send_file, make_response, Response
import re
from flask_sqlalchemy import SQLAlchemy
from flask_bcrypt import Bcrypt
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta, timezone
import os
import secrets
from dotenv import load_dotenv
from functools import wraps
from difflib import SequenceMatcher
import re as _re
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

import json
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
import io
import re
from gemini_client import ask_gemini
from PyPDF2 import PdfReader
from docx import Document as DocxDocument
from pptx import Presentation
from openpyxl import load_workbook
import queue
import threading

load_dotenv()



app = Flask(__name__)
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY', secrets.token_hex(16))
# PostgreSQL configuration with fallback to SQLite for development
_db_url = os.getenv('DATABASE_URL', 'sqlite:///instance/virtual_teaching_assistant.db')
if _db_url.startswith('postgres://'):
    _db_url = _db_url.replace('postgres://', 'postgresql+pg8000://', 1)
app.config['SQLALCHEMY_DATABASE_URI'] = _db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['UPLOAD_FOLDER'] = os.getenv('UPLOAD_FOLDER', 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10MB max file size to match frontend

# Ensure SQLite directory exists when using local file DB
try:
    if _db_url.startswith('sqlite:///'):
        _sqlite_path = _db_url.replace('sqlite:///', '', 1)
        _sqlite_dir = os.path.dirname(_sqlite_path)
        if _sqlite_dir:
            os.makedirs(_sqlite_dir, exist_ok=True)
except:
    pass

# Initialize extensions
db = SQLAlchemy(app)
bcrypt = Bcrypt(app)
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'

# Create upload directory if it doesn't exist
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

pass

def role_required(role):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                flash('Access denied. Please log in.', 'error')
                return redirect(url_for('login'))
            cls = current_user.__class__.__name__
            r = getattr(current_user, 'role', None)
            user_role = r() if callable(r) else r
            if role == 'superuser' and cls == 'Superuser':
                return f(*args, **kwargs)
            if role == 'admin' and cls == 'Admin':
                return f(*args, **kwargs)
            if user_role == role:
                return f(*args, **kwargs)
            flash('Access denied. Insufficient permissions.', 'error')
            return redirect(url_for('login'))
        return decorated_function
    return decorator

# Import and initialize models after app initialization to avoid circular imports
from models import create_models
User, Document, Quiz, Question, QuizResult, ChatHistory, ActivityLog, Superuser, Teacher, Student, StudentQuizResult, CourseAssignment, CourseStudentAssignment, Notification, StudentNotification, Announcement, AnnouncementDelivery, Assignment, Admin, AssignmentSubmission, AssignmentComment, AssignmentSolution, CopiedAssignment, QuizAccessSetting, AIQuizFeedback = create_models(db)

try:
    with app.app_context():
        db.create_all()
except:
    try:
        db.session.rollback()
    except:
        pass

_teacher_quiz_event_queues = {}

def _publish_quiz_submission_event_for_quiz(quiz_id):
    try:
        q = db.session.get(Quiz, quiz_id)
        teacher_id = None
        if q and getattr(q, 'teacher_id', None):
            teacher_id = q.teacher_id
        if not teacher_id and q and getattr(q, 'course_assignment_id', None):
            ca = db.session.get(CourseAssignment, q.course_assignment_id)
            if ca:
                teacher_id = getattr(ca, 'teacher_id', None)
        if not teacher_id and q and getattr(q, 'created_by', None):
            try:
                teacher_id = int(q.created_by)
            except:
                teacher_id = None
        if teacher_id is None:
            return
        if teacher_id not in _teacher_quiz_event_queues:
            _teacher_quiz_event_queues[teacher_id] = queue.Queue()
        payload = json.dumps({'type': 'quiz_submission', 'quiz_id': quiz_id, 'ts': datetime.utcnow().isoformat()})
        _teacher_quiz_event_queues[teacher_id].put(payload)
    except:
        pass

def _create_quiz_notification_for_teacher(quiz_id):
    try:
        q = db.session.get(Quiz, quiz_id)
        teacher_id = None
        if q and getattr(q, 'teacher_id', None):
            teacher_id = q.teacher_id
        if not teacher_id and q and getattr(q, 'course_assignment_id', None):
            ca = db.session.get(CourseAssignment, q.course_assignment_id)
            if ca:
                teacher_id = getattr(ca, 'teacher_id', None)
        if not teacher_id and q and getattr(q, 'created_by', None):
            try:
                teacher_id = int(q.created_by)
            except:
                teacher_id = None
        if teacher_id is None:
            return
        course_assignment_id = getattr(q, 'course_assignment_id', None)
        if not course_assignment_id:
            return
        course_name = getattr(q, 'course_name', None) or (getattr(getattr(q, 'course_assignment', None), 'course_name', None))
        msg = f'New quiz submission received for {course_name or "course"}'
        n = Notification(teacher_id=teacher_id, course_assignment_id=course_assignment_id, message=msg, is_read=False)
        db.session.add(n)
        db.session.commit()
    except:
        try:
            db.session.rollback()
        except:
            pass

def _schedule_quiz_release_event(quiz_id, delay_seconds):
    def _task():
        try:
            with app.app_context():
                _publish_quiz_submission_event_for_quiz(quiz_id)
                _create_quiz_notification_for_teacher(quiz_id)
        except:
            pass
    try:
        t = threading.Timer(max(0, float(delay_seconds or 0)), _task)
        t.daemon = True
        t.start()
    except:
        try:
            _task()
        except:
            pass

# Global helper function for flexible password checking
def check_password_secure(stored_password, input_password):
    """Check password with flexible support for various formats"""
    try:
        # Method 1: Try bcrypt hash verification (for hashed passwords)
        if bcrypt.check_password_hash(stored_password, input_password):
            return True
    except:
        pass
    
    try:
        # Method 2: Direct plain text comparison (for plain text passwords)
        if stored_password == input_password:
            return True
    except:
        pass
    
    try:
        # Method 3: Handle byte string passwords
        if hasattr(stored_password, 'decode'):
            if stored_password.decode('utf-8') == input_password:
                return True
        elif str(stored_password) == str(input_password):
            return True
    except:
        pass
    
    try:
        # Method 4: Handle complex generated passwords with special characters
        # Strip whitespace and compare as strings
        if str(stored_password).strip() == str(input_password).strip():
            return True
    except:
        pass
    
    try:
        # Method 5: Case-insensitive comparison for flexibility
        if str(stored_password).lower() == str(input_password).lower():
            return True
    except:
        pass
    
    # If no password validation method succeeds, deny access
    return False

# User loader for Flask-Login (after models import)
@login_manager.user_loader
def load_user(user_id):
    # Check if it's a superuser first (prefixed with 'su_')
    if user_id.startswith('su_'):
        superuser_id = int(user_id[3:])
        return db.session.get(Superuser, superuser_id)
    # Check if it's a teacher (prefixed with 'teacher_')
    elif user_id.startswith('teacher_'):
        teacher_id = int(user_id[8:])
        return db.session.get(Teacher, teacher_id)
    # Check if it's a student (prefixed with 'student_')
    elif user_id.startswith('student_'):
        student_id = int(user_id[8:])
        return db.session.get(Student, student_id)
    # Check if it's an admin (prefixed with 'admin_')
    elif user_id.startswith('admin_'):
        admin_id = int(user_id[6:])
        return db.session.get(Admin, admin_id)
    else:
        try:
            admin_obj = db.session.get(Admin, int(user_id))
            if admin_obj:
                return admin_obj
        except:
            pass
        try:
            return db.session.get(User, int(user_id))
        except:
            return None

def _normalize_ans_text(s):
    t = re.sub(r'[^a-z0-9 ]+', ' ', str(s or '').strip().lower())
    t = re.sub(r'\s+', ' ', t).strip()
    return t

def _compute_theoretical_award(nt, ct_norm, points):
    ratio = SequenceMatcher(None, nt, ct_norm).ratio()
    stop = {
        'the','and','with','from','that','this','have','will','would','could','should','into','onto','about','above','below','under','over','between','among','such','more','less','very','much','many','also','become','being','been','were','was','are','is','for','which','within','without','their','there','then','than','upon','through'
    }
    sig = [w for w in re.findall(r'\b[a-z0-9]{4,}\b', ct_norm) if w not in stop]
    uniq = list(dict.fromkeys(sig))
    matches = sum(1 for w in uniq if w in nt)
    coverage = (matches / len(uniq)) if uniq else 0
    pts = points or 1
    if nt and ct_norm and (nt == ct_norm or ratio >= 0.9 or coverage >= 0.85):
        return pts, ratio, coverage
    if ratio >= 0.8 and coverage >= 0.7:
        return max(1, int(round(pts * 0.8))), ratio, coverage
    if ratio >= 0.7 and coverage >= 0.6:
        return max(1, int(round(pts * 0.6))), ratio, coverage
    if ratio >= 0.6 and coverage >= 0.4:
        return max(1, int(round(pts * 0.4))), ratio, coverage
    if coverage >= 0.25:
        return max(1, int(round(pts * 0.25))), ratio, coverage
    return 0, ratio, coverage

# Utility function to remove asterisks and hash characters from text
def remove_asterisks_and_hashes(text):
    """
    Remove all literal asterisk (*) and hash (#) characters from text while preserving formatting.
    This function maintains the visual hierarchy and structure of the content.
    """
    if not text:
        return text
    
    # Remove all literal asterisks and hash characters
    cleaned_text = text.replace('*', '').replace('#', '')
    
    # Clean up leading/trailing whitespace on each line while preserving line breaks
    lines = cleaned_text.split('\n')
    cleaned_lines = []
    
    for line in lines:
        # Clean up multiple spaces within each line, but preserve line structure
        cleaned_line = re.sub(r'[ \t]+', ' ', line.strip())
        cleaned_lines.append(cleaned_line)
    
    return '\n'.join(cleaned_lines)

def process_solution_content_for_pdf(content):
    """
    Process solution content to format questions with bold numbers and proper spacing for PDF generation.
    Returns a list of formatted paragraphs ready for PDF generation.
    """
    if not content:
        return []
    
    # Clean content first
    clean_content = remove_asterisks_and_hashes(content)
    content_lines = clean_content.split('\n')
    # Filter out reference sections and external links (while preserving marks like [5 marks])
    content_lines = [
        line for line in content_lines
        if not re.match(r'^\s*(references|sources|bibliography)\b', line.strip(), flags=re.IGNORECASE)
        and 'http://' not in line.lower()
        and 'https://' not in line.lower()
        and 'www.' not in line.lower()
        and 'doi:' not in line.lower()
    ]
    
    formatted_paragraphs = []
    current_question = {'number': None, 'title': '', 'question_text': '', 'answer_lines': []}
    current_section = None  # 'question_header', 'assignment_question', 'solution'
    current_paragraph = ''
    
    def add_answer_paragraphs(answer_lines):
        """Helper function to process answer lines into proper paragraphs and detect tables"""
        if not answer_lines:
            return
            
        current_para = ''
        table_lines = []
        in_table = False
        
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
            if len(table_lines) < 2:  # Need at least header and one data row
                return False
                
            # Clean and split table lines
            processed_rows = []
            for line in table_lines:
                # Split by pipe and clean up
                if '|' in line:
                    cells = [cell.strip() for cell in line.split('|') if cell.strip()]
                    if cells:
                        # Filter out separator rows that contain only dashes, pipes, or whitespace
                        is_separator_row = True
                        for cell in cells:
                            # Check if cell contains meaningful content (not just dashes, pipes, or whitespace)
                            cleaned_cell = cell.replace('-', '').replace('|', '').replace(' ', '').replace('\t', '')
                            if cleaned_cell:  # If there's any content left after removing separators
                                is_separator_row = False
                                break
                        
                        # Only add the row if it's not a separator row
                        if not is_separator_row:
                            processed_rows.append(cells)
            
            if len(processed_rows) >= 2:
                # Add table to formatted paragraphs
                formatted_paragraphs.append(('table', processed_rows))
                return True
            return False
        
        for line in answer_lines:
            line = line.strip()
            # Skip reference sections and links
            lowered = line.lower()
            if lowered.startswith(('references', 'sources', 'bibliography')) or 'http://' in line or 'https://' in line or 'www.' in line or 'doi:' in lowered:
                continue
            if not line:
                # Empty line
                if in_table:
                    # End of table
                    if process_table(table_lines):
                        table_lines = []
                        in_table = False
                    else:
                        # Not a valid table, treat as regular content
                        for table_line in table_lines:
                            if current_para:
                                current_para += f" {table_line}"
                            else:
                                current_para = table_line
                        table_lines = []
                        in_table = False
                
                # Regular paragraph break
                if current_para.strip():
                    formatted_paragraphs.append(('answer', current_para.strip()))
                    current_para = ''
                    
            elif detect_table_line(line):
                # Table line detected
                if current_para.strip():
                    formatted_paragraphs.append(('answer', current_para.strip()))
                    current_para = ''
                
                table_lines.append(line)
                in_table = True
                
            elif in_table and (line.startswith(('Learning Type', 'Type', 'Aspect', 'Supervised', 'Unsupervised', 'Reinforcement')) or '|' in line):
                # Continue table
                table_lines.append(line)
                
            elif line.startswith(('•', '-', '*', '1.', '2.', '3.', '4.', '5.')):
                # Bullet point or numbered list
                if in_table:
                    # End table first
                    if process_table(table_lines):
                        table_lines = []
                        in_table = False
                    else:
                        for table_line in table_lines:
                            if current_para:
                                current_para += f" {table_line}"
                            else:
                                current_para = table_line
                        table_lines = []
                        in_table = False
                
                if current_para.strip():
                    formatted_paragraphs.append(('answer', current_para.strip()))
                    current_para = ''
                formatted_paragraphs.append(('bullet', line))
                
            elif line.endswith('.') and len(line) > 50:
                # Likely end of a sentence/paragraph
                if in_table:
                    # End table first
                    if process_table(table_lines):
                        table_lines = []
                        in_table = False
                    else:
                        for table_line in table_lines:
                            if current_para:
                                current_para += f" {table_line}"
                            else:
                                current_para = table_line
                        table_lines = []
                        in_table = False
                
                if current_para:
                    current_para += f" {line}"
                else:
                    current_para = line
                formatted_paragraphs.append(('answer', current_para.strip()))
                current_para = ''
                
            else:
                # Regular text
                if in_table:
                    # Check if this continues the table or ends it
                    if any(keyword in line for keyword in ['Learning Type', 'Type', 'Aspect', 'Supervised', 'Unsupervised', 'Reinforcement']):
                        table_lines.append(line)
                    else:
                        # End table
                        if process_table(table_lines):
                            table_lines = []
                            in_table = False
                        else:
                            for table_line in table_lines:
                                if current_para:
                                    current_para += f" {table_line}"
                                else:
                                    current_para = table_line
                            table_lines = []
                            in_table = False
                        
                        # Continue with regular text
                        if current_para:
                            current_para += f" {line}"
                        else:
                            current_para = line
                else:
                    # Continue current paragraph
                    if current_para:
                        current_para += f" {line}"
                    else:
                        current_para = line
        
        # Handle any remaining content
        if in_table:
            if process_table(table_lines):
                pass  # Table was processed
            else:
                # Add table lines as regular content
                for table_line in table_lines:
                    if current_para:
                        current_para += f" {table_line}"
                    else:
                        current_para = table_line
        
        # Add any remaining paragraph
        if current_para.strip():
            formatted_paragraphs.append(('answer', current_para.strip()))
    
    for line in content_lines:
        line = line.strip()
        if not line:
            if current_section == 'solution':
                # Empty line in solution - add to answer lines for paragraph processing
                current_question['answer_lines'].append('')
            continue
            
        # Detect strong question headers uniformly: "Question N", "<b>Question N</b>", "QN", "Q N", with optional colon
        q_match = re.match(r'^(?:<b>\s*)?question\s*(\d+)\s*[:\.\)]?\s*(.*?)(?:</b>)?\s*$', line, flags=re.IGNORECASE)
        q_prefix_match = re.match(r'^(?:<b>\s*)?q(?:uestion)?\s*[:\-]?\s*(\d+)\s*[:\.\)]?\s*(.*?)(?:</b>)?\s*$', line, flags=re.IGNORECASE)
        if q_match or q_prefix_match:
            # Close previous question if exists
            if current_question['number']:
                # Add question header with bold number and colon (normalized "Question N:" format)
                question_header = f"<b>Question {current_question['number']}: </b>{current_question['title']}"
                formatted_paragraphs.append(('question_header', question_header))
                
                # Add assignment question text if exists
                if current_question['question_text']:
                    formatted_paragraphs.append(('question_text', current_question['question_text']))
                
                # Process answer lines into proper paragraphs
                add_answer_paragraphs(current_question['answer_lines'])
                
                # Add blank line after each question
                formatted_paragraphs.append(('spacer', ''))
            
            # Extract question number and any inline title
            if q_match:
                num = q_match.group(1).strip()
                # If the match included a bold tag, group(2) may be empty; capture remainder after closing </b>
                raw_after = q_match.group(2) or ''
                if not raw_after and '</b>' in line:
                    title_part = line.split('</b>', 1)[1].strip()
                else:
                    title_part = raw_after.strip()
            else:
                num = q_prefix_match.group(1).strip()
                raw_after = q_prefix_match.group(2) or ''
                if not raw_after and '</b>' in line:
                    title_part = line.split('</b>', 1)[1].strip()
                else:
                    title_part = raw_after.strip()
            
            current_question = {
                'number': num,
                'title': title_part,
                'question_text': '',
                'answer_lines': []
            }
            # Default to solution so following lines are treated as answers if no explicit "Answer:" label
            current_section = 'solution'
        
        # Generic numeric-only question headers: "1.", "1)". Keep restricted to non-solution to avoid bullet list confusion.
        elif current_section != 'solution':
            m = re.match(r'^(\d+)[\.\)]\s*(.*)$', line, flags=re.IGNORECASE)
            if m:
                # Close previous question if exists
                if current_question['number']:
                    question_header = f"<b>Question {current_question['number']}</b> {current_question['title']}"
                    formatted_paragraphs.append(('question_header', question_header))
                    if current_question['question_text']:
                        formatted_paragraphs.append(('question_text', current_question['question_text']))
                    add_answer_paragraphs(current_question['answer_lines'])
                    formatted_paragraphs.append(('spacer', ''))
                
                num = m.group(1).strip()
                rest = (m.group(2) or '').strip()
                current_question = {
                    'number': num,
                    'title': '',
                    'question_text': rest,
                    'answer_lines': []
                }
                # Default to solution (answers) so subsequent lines are captured as answer content
                current_section = 'solution'
                continue
        
        elif 'assignment question:' in line.lower():
            # Start of assignment question section
            question_text = line.split(':', 1)[1] if ':' in line else ''
            current_question['question_text'] = question_text.strip()
            current_section = 'assignment_question'
            
        elif 'solution:' in line.lower() or 'answer:' in line.lower():
            # Start of solution section
            answer_text = line.split(':', 1)[1] if ':' in line else ''
            if answer_text.strip():
                current_question['answer_lines'].append(answer_text.strip())
            current_section = 'solution'
            
        else:
            # Regular text - add to current section
            if current_section == 'assignment_question':
                if current_question['question_text']:
                    current_question['question_text'] += f" {line}"
                else:
                    current_question['question_text'] = line
                    
            elif current_section == 'solution':
                current_question['answer_lines'].append(line)
                    
            elif current_section == 'question_header':
                # Additional text after question header
                if current_question['title']:
                    current_question['title'] += f" {line}"
                else:
                    current_question['title'] = line
            else:
                # If we haven't detected a section yet, treat as question text
                if current_question['question_text']:
                    current_question['question_text'] += f" {line}"
                else:
                    current_question['question_text'] = line
    
    # Close the last question
    if current_question['number']:
        # Add question header with bold number and colon (normalized "Question N:" format)
        question_header = f"<b>Question {current_question['number']}: </b>{current_question['title']}"
        formatted_paragraphs.append(('question_header', question_header))
        
        # Add assignment question text if exists
        if current_question['question_text']:
            formatted_paragraphs.append(('question_text', current_question['question_text']))
        
        # Process answer lines into proper paragraphs
        add_answer_paragraphs(current_question['answer_lines'])
    
    return formatted_paragraphs

# Authentication routes
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        try:
            data = request.get_json() if request.is_json else request.form
            user_id = data.get('email')  # Using 'email' field for user ID input
            password = data.get('password')
            
            # Validate input data
            if not user_id or not password:
                error_msg = 'Email/ID and password are required'
                if request.is_json:
                    return jsonify({'success': False, 'message': error_msg}), 400
                else:
                    flash(error_msg, 'error')
                    return render_template('login.html')
            


            # First, try to find admin by custom admin_id
            admin = Admin.query.filter_by(admin_id=user_id).first()
            if admin and check_password_secure(admin.password, password):
                login_user(admin)
                
                # Log activity for admin
                activity = ActivityLog(
                    user_id=admin.id,
                    activity_type='login',
                    description=f'Admin {admin.name} logged in',
                    ip_address=request.remote_addr
                )
                db.session.add(activity)
                db.session.commit()
                
                if request.is_json:
                    return jsonify({
                        'success': True,
                        'role': 'admin',
                        'redirect': '/admin_dashboard'
                    })
                else:
                    return redirect(url_for('admin_dashboard'))

            # Second, try to find superuser by custom superuser_id (like HD-01)
            superuser = Superuser.query.filter_by(superuser_id=user_id).first()
            if superuser and check_password_secure(superuser.password, password):
                login_user(superuser)
                
                # Log activity (create a simple log for superuser)
                activity = ActivityLog(
                    user_id=superuser.id,
                    activity_type='login',
                    description=f'Superuser {superuser.name} logged in',
                    ip_address=request.remote_addr
                )
                db.session.add(activity)
                db.session.commit()
                
                if request.is_json:
                    response = jsonify({
                        'success': True,
                        'role': 'superuser',
                        'redirect': '/superuser_dashboard'
                    })
                    # Add cache control headers to prevent caching issues
                    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
                    response.headers['Pragma'] = 'no-cache'
                    response.headers['Expires'] = '0'
                    return response
                else:
                    response = redirect(url_for('superuser_dashboard'))
                    # Add cache control headers to prevent caching issues
                    response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
                    response.headers['Pragma'] = 'no-cache'
                    response.headers['Expires'] = '0'
                    return response
            
            # Fallback: try to find superuser by integer ID for backward compatibility
            try:
                superuser = db.session.get(Superuser, int(user_id))
                if superuser and check_password_secure(superuser.password, password):
                    login_user(superuser)
                    
                    # Log activity (create a simple log for superuser)
                    activity = ActivityLog(
                        user_id=superuser.id,
                        activity_type='login',
                        description=f'Superuser {superuser.name} logged in',
                        ip_address=request.remote_addr
                    )
                    db.session.add(activity)
                    db.session.commit()
                    
                    if request.is_json:
                        response = jsonify({
                            'success': True,
                            'role': 'superuser',
                            'redirect': '/superuser_dashboard'
                        })
                        # Add cache control headers to prevent caching issues
                        response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
                        response.headers['Pragma'] = 'no-cache'
                        response.headers['Expires'] = '0'
                        return response
                    else:
                        response = redirect(url_for('superuser_dashboard'))
                        # Add cache control headers to prevent caching issues
                        response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
                        response.headers['Pragma'] = 'no-cache'
                        response.headers['Expires'] = '0'
                        return response
            except (ValueError, TypeError):
                pass
        
            # Second, try to find teacher by ID (both integer ID and teacher_id)
            teacher = None
            
            # First try to find by teacher_id (department-based ID like AI-T01)
            teacher = Teacher.query.filter_by(teacher_id=user_id).first()
            
            # If not found, try to find by integer ID (for backward compatibility)
            if not teacher:
                try:
                    teacher = db.session.get(Teacher, int(user_id))
                except (ValueError, TypeError):
                    pass
            
            if teacher and check_password_secure(teacher.password, password):
                login_user(teacher)
                
                # Log activity for teacher
                activity = ActivityLog(
                    user_id=teacher.id,
                    activity_type='login',
                    description=f'Teacher {teacher.name} logged in',
                    ip_address=request.remote_addr
                )
                db.session.add(activity)
                db.session.commit()
                
                if request.is_json:
                    return jsonify({
                        'success': True,
                        'role': 'teacher',
                        'redirect': '/teacher_dashboard'
                    })
                else:
                    return redirect(url_for('teacher_dashboard'))
        
            # Third, try to find student by student_id
            try:
                student = Student.query.filter_by(student_id=user_id).first()
                if student and check_password_secure(student.password, password):
                    login_user(student)
                    
                    # Log activity for student
                    activity = ActivityLog(
                        user_id=student.id,
                        activity_type='login',
                        description=f'Student {student.name} logged in',
                        ip_address=request.remote_addr
                    )
                    db.session.add(activity)
                    db.session.commit()
                    
                    if request.is_json:
                        return jsonify({
                            'success': True,
                            'role': 'student',
                            'redirect': '/student_dashboard'
                        })
                    else:
                        return redirect(url_for('student_dashboard'))
            except (ValueError, TypeError):
                pass
        
            # If not a superuser, teacher, or student, try regular user authentication
            try:
                user = db.session.get(User, int(user_id))
            except (ValueError, TypeError):
                user = None
            
            if user and check_password_secure(user.password_hash, password):
                login_user(user)
                
                # Log activity
                activity = ActivityLog(
                    user_id=user.id,
                    activity_type='login',
                    description=f'{user.role} logged in',
                    ip_address=request.remote_addr
                )
                db.session.add(activity)
                db.session.commit()
                
                if request.is_json:
                    return jsonify({
                        'success': True,
                        'role': user.role,
                        'redirect': f'/{user.role}_dashboard'
                    })
                else:
                    return redirect(url_for(f'{user.role}_dashboard'))
            else:
                if request.is_json:
                    return jsonify({'success': False, 'message': 'Invalid credentials'}), 401
                else:
                    flash('Invalid credentials', 'error')
                    return render_template('login.html')
                
        except Exception as e:
            # Log the error for debugging
            print(f"Login error: {str(e)}")
            error_msg = 'An error occurred during login. Please try again.'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 500
            else:
                flash(error_msg, 'error')
                return render_template('login.html')
    
    return render_template('login.html')

@app.route('/logout')
@login_required
def logout():
    # Log activity
    # Check if current_user has role attribute (User) or is a Superuser
    if hasattr(current_user, 'role'):
        user_role = current_user.role
    else:
        user_role = 'superuser'  # Superuser objects don't have role attribute
    
    activity = ActivityLog(
        user_id=current_user.id,
        activity_type='logout',
        description=f'{user_role} logged out',
        ip_address=request.remote_addr
    )
    db.session.add(activity)
    db.session.commit()
    
    logout_user()
    return redirect(url_for('index'))

# Superuser routes
@app.route('/superuser_dashboard')
@login_required
@role_required('superuser')
def superuser_dashboard():
    # Get current superuser ID - handle both string and integer IDs
    if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
        superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
    else:
        superuser_id = int(current_user.id)  # Direct integer ID
        
    teachers = Teacher.query.filter_by(superuser_id=superuser_id).all()
    teacher_counts = dict(
        db.session.query(
            Teacher.id,
            db.func.count(db.func.distinct(CourseStudentAssignment.student_id))
        ).outerjoin(CourseAssignment, CourseAssignment.teacher_id == Teacher.id)
         .outerjoin(CourseStudentAssignment, CourseStudentAssignment.course_assignment_id == CourseAssignment.id)
         .filter(Teacher.superuser_id == superuser_id)
         .group_by(Teacher.id)
         .all()
    )
    for t in teachers:
        t.student_count = int(teacher_counts.get(t.id, 0) or 0)
    students = Student.query.filter_by(superuser_id=superuser_id).all()
    recent_activities = ActivityLog.query.order_by(ActivityLog.created_at.desc()).limit(20).all()
    
    # Get assigned courses data
    assigned_courses = db.session.query(
        CourseAssignment,
        Teacher.name.label('teacher_name'),
        db.func.count(CourseStudentAssignment.student_id).label('student_count')
    ).join(
        Teacher, CourseAssignment.teacher_id == Teacher.id
    ).outerjoin(
        CourseStudentAssignment, CourseAssignment.id == CourseStudentAssignment.course_assignment_id
    ).filter(
        CourseAssignment.superuser_id == superuser_id
    ).group_by(CourseAssignment.id).all()
    
    return render_template('superuser_dashboard.html', 
                         teachers=teachers, 
                         students=students, 
                         activities=recent_activities,
                         assigned_courses=assigned_courses,
                         config=app.config)

@app.route('/add_teacher', methods=['POST'])
@login_required
@role_required('superuser')
def add_teacher():
    try:
        data = request.get_json() if request.is_json else request.form
        name = data.get('name')
        email = data.get('email')
        password = data.get('password')
        
        # Validate input data
        if not name or not email or not password:
            error_msg = 'All fields (name, email, password) are required'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('superuser_dashboard'))
        
        # Check if email already exists in Teacher table
        if Teacher.query.filter_by(email=email).first():
            if request.is_json:
                return jsonify({'success': False, 'message': 'Email already exists'}), 400
            else:
                flash('Email already exists', 'error')
                return redirect(url_for('superuser_dashboard'))
        
        # Generate department-based teacher ID
        # Get the superuser's department
        superuser = Superuser.query.get(current_user.id)
        if not superuser:
            if request.is_json:
                return jsonify({'success': False, 'message': 'Superuser not found'}), 400
            else:
                flash('Superuser not found', 'error')
                return redirect(url_for('superuser_dashboard'))
        
        department_prefix = generate_department_prefix(superuser.department)
        teacher_id = get_next_teacher_number(department_prefix)
        
        # Create new teacher
        hashed_password = bcrypt.generate_password_hash(password).decode('utf-8')
        teacher = Teacher(
            teacher_id=teacher_id,
            name=name,
            email=email,
            password=hashed_password,
            plain_password=password,  # Store plain password for superuser display
            superuser_id=current_user.id
        )
        
        db.session.add(teacher)
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='add_teacher',
            description=f'Added teacher: {name} ({email}) with ID: {teacher_id}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        if request.is_json:
            return jsonify({
                'success': True, 
                'message': f'Teacher added successfully. Login ID: {teacher_id}', 
                'teacher_id': teacher.id,
                'login_id': teacher_id
            })
        else:
            flash(f'Teacher added successfully. Login ID: {teacher_id}', 'success')
            return redirect(url_for('superuser_dashboard'))
            
    except Exception as e:
        db.session.rollback()
        error_msg = f'Error adding teacher: {str(e)}'
        if request.is_json:
            return jsonify({'success': False, 'message': error_msg}), 500
        else:
            flash(error_msg, 'error')
            return redirect(url_for('superuser_dashboard'))

@app.route('/update_teacher/<int:teacher_id>', methods=['PUT'])
@login_required
@role_required('superuser')
def update_teacher(teacher_id):
    try:
        data = request.get_json() if request.is_json else request.form
        name = data.get('name')
        email = data.get('email')
        password = data.get('password', None)

        # Validate required fields
        if not name or not email:
            return jsonify({'success': False, 'message': 'Name and email are required'}), 400

        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID

        # Find the teacher (only teachers created by current superuser)
        teacher = Teacher.query.filter_by(id=teacher_id, superuser_id=superuser_id).first()
        if not teacher:
            return jsonify({'success': False, 'message': 'Teacher not found'}), 404

        # Check if email already used by another teacher
        existing = Teacher.query.filter(
            Teacher.email == email,
            Teacher.id != teacher_id,
            Teacher.superuser_id == superuser_id
        ).first()
        if existing:
            return jsonify({'success': False, 'message': 'Email already in use by another teacher'}), 400

        # Update fields
        teacher.name = name
        teacher.email = email
        if password and password.strip():
            teacher.password = bcrypt.generate_password_hash(password).decode('utf-8')
            teacher.plain_password = password

        db.session.commit()

        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='update_teacher',
            description=f'Updated teacher: {teacher.name} ({teacher.email})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()

        return jsonify({'success': True, 'message': 'Teacher updated successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error updating teacher: {str(e)}'}), 500

@app.route('/delete_teacher/<int:teacher_id>', methods=['DELETE'])
@login_required
@role_required('superuser')
def delete_teacher(teacher_id):
    try:
        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
            
        # Find the teacher (only teachers created by current superuser)
        teacher = Teacher.query.filter_by(id=teacher_id, superuser_id=superuser_id).first()
        if not teacher:
            return jsonify({'success': False, 'message': 'Teacher not found'}), 404
        
        teacher_name = teacher.name
        teacher_email = teacher.email
        
        # Check if teacher has students assigned
        student_count = User.query.filter_by(teacher_id=teacher_id).count()
        if student_count > 0:
            return jsonify({
                'success': False, 
                'message': f'Cannot delete teacher. They have {student_count} student(s) assigned. Please reassign or remove students first.'
            }), 400
        
        # Check if teacher has any course assignments
        course_assignments = CourseAssignment.query.filter_by(teacher_id=teacher.id).all()
        if course_assignments:
            course_names = [ca.course_name for ca in course_assignments]
            return jsonify({
                'success': False, 
                'message': f'Cannot delete teacher. They are assigned to {len(course_assignments)} course(s): {", ".join(course_names)}. Please remove course assignments first.'
            }), 400
        
        # Delete the teacher
        db.session.delete(teacher)
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='delete_teacher',
            description=f'Deleted teacher: {teacher_name} ({teacher_email})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({'success': True, 'message': f'Teacher {teacher_name} deleted successfully'})
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error deleting teacher: {str(e)}'}), 500

@app.route('/delete_student/<int:student_id>', methods=['DELETE'])
@login_required
@role_required('superuser')
def delete_student(student_id):
    try:
        # Find the student
        student = User.query.filter(
            User.id == student_id,
            User.role == 'student'
        ).first()
        
        if not student:
            return jsonify({'success': False, 'message': 'Student not found or not under your supervision'}), 404
        
        student_name = student.name
        student_email = student.email
        student_roll = student.roll_number
        teacher_name = student.teacher.name if student.teacher else 'N/A'
        
        # Use raw SQL to avoid ORM circular dependency issues
        # This bypasses the complex relationship mappings that cause the circular dependency
        
        # 1. Update self-referential relationships
        db.session.execute(
            db.text("UPDATE user SET teacher_id = NULL WHERE teacher_id = :student_id"),
            {'student_id': student_id}
        )
        
        # 2. Update document references
        db.session.execute(
            db.text("UPDATE document SET uploaded_by = NULL WHERE uploaded_by = :student_id"),
            {'student_id': student_id}
        )
        
        # 3. Update quiz references
        db.session.execute(
            db.text("UPDATE quiz SET created_by = NULL WHERE created_by = :student_id"),
            {'student_id': student_id}
        )
        
        # 4. Delete related records
        db.session.execute(
            db.text("DELETE FROM quiz_result WHERE student_id = :student_id"),
            {'student_id': student_id}
        )
        
        db.session.execute(
            db.text("DELETE FROM chat_history WHERE user_id = :student_id"),
            {'student_id': student_id}
        )
        
        db.session.execute(
            db.text("DELETE FROM activity_log WHERE user_id = :student_id"),
            {'student_id': student_id}
        )
        
        # 5. Delete the student record
        db.session.execute(
            db.text("DELETE FROM user WHERE id = :student_id"),
            {'student_id': student_id}
        )
        
        # 6. Log the activity (do this after deletion to avoid circular dependency)
        db.session.execute(
            db.text("""
                INSERT INTO activity_log (user_id, activity_type, description, ip_address, created_at)
                VALUES (:user_id, :activity_type, :description, :ip_address, :created_at)
            """),
            {
                'user_id': current_user.id,
                'activity_type': 'delete_student',
                'description': f'Deleted student: {student_name} (Roll: {student_roll}, Email: {student_email}, Teacher: {teacher_name})',
                'ip_address': request.remote_addr,
                'created_at': datetime.utcnow()
            }
        )
        
        # Commit all changes
        db.session.commit()
        
        return jsonify({'success': True, 'message': f'Student {student_name} deleted successfully'})
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error deleting student: {str(e)}'}), 500

def generate_department_prefix(department_name):
    """
    Generate department prefix from department name.
    Takes the first character of each word and joins them.
    Example: 'Artificial Intelligence' -> 'AI'
    """
    if not department_name:
        return 'UN'  # Default for unknown department
    
    words = department_name.strip().split()
    prefix = ''.join(word[0].upper() for word in words if word)
    return prefix if prefix else 'UN'

def get_next_student_number(department_prefix):
    """
    Get the next sequential number for a department.
    Returns the next number in format: XX-01, XX-02, etc.
    """
    # Find all students with IDs starting with this department prefix
    pattern = f"{department_prefix}-%"
    existing_students = Student.query.filter(Student.student_id.like(pattern)).all()
    
    if not existing_students:
        return f"{department_prefix}-01"
    
    # Extract numbers from existing IDs and find the highest
    max_number = 0
    for student in existing_students:
        try:
            # Extract number part after the prefix and dash
            number_part = student.student_id.split('-')[1]
            number = int(number_part)
            max_number = max(max_number, number)
        except (IndexError, ValueError):
            continue
    
    # Return next number with zero padding
    next_number = max_number + 1
    return f"{department_prefix}-{next_number:02d}"

def get_next_teacher_number(department_prefix):
    """
    Get the next sequential number for a teacher in a department.
    Returns the next number in format: XX-T01, XX-T02, etc.
    """
    # Find all teachers with IDs starting with this department prefix and containing T
    pattern = f"{department_prefix}-T%"
    existing_teachers = Teacher.query.filter(Teacher.teacher_id.like(pattern)).all()
    
    if not existing_teachers:
        return f"{department_prefix}-T01"
    
    # Extract numbers from existing IDs and find the highest
    max_number = 0
    for teacher in existing_teachers:
        try:
            # Extract number part after the prefix, T, and dash (e.g., "AI-T01" -> "01")
            parts = teacher.teacher_id.split('-T')
            if len(parts) == 2:
                number = int(parts[1])
                max_number = max(max_number, number)
        except (IndexError, ValueError):
            continue
    
    # Return next number with zero padding
    next_number = max_number + 1
    return f"{department_prefix}-T{next_number:02d}"

@app.route('/get_next_teacher_id_preview', methods=['GET'])
@login_required
@role_required('superuser')
def get_next_teacher_id_preview():
    """Get preview of the next teacher ID that will be generated"""
    try:
        # Get department prefix
        department_prefix = generate_department_prefix(current_user.department)
        
        # Get next teacher ID
        next_teacher_id = get_next_teacher_number(department_prefix)
        
        return jsonify({
            'success': True,
            'next_teacher_id': next_teacher_id,
            'department': current_user.department,
            'department_prefix': department_prefix
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error getting teacher ID preview: {str(e)}'
        }), 500

@app.route('/add_student_superuser', methods=['POST'])
@login_required
@role_required('superuser')
def add_student_superuser():
    try:
        data = request.get_json() if request.is_json else request.form
        name = data.get('name')
        roll_no = data.get('roll_no')
        password = data.get('password')
        session = data.get('session')
        
        # Validate required fields
        if not all([name, roll_no, password, session]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400
        
        # Check if roll number already exists in the same session
        existing_student = Student.query.filter_by(roll_no=roll_no, session=session).first()
        if existing_student:
            return jsonify({'success': False, 'message': f'Roll number {roll_no} already exists in session {session}'}), 400
        
        # Generate department-based student ID
        # Get the superuser's department
        superuser = Superuser.query.get(current_user.id)
        if not superuser:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 400
        
        # Generate department prefix and get next sequential number
        department_prefix = generate_department_prefix(superuser.department)
        student_id = get_next_student_number(department_prefix)
        
        # Hash password
        hashed_password = bcrypt.generate_password_hash(password).decode('utf-8')
        
        # Create new student
        student = Student(
            student_id=student_id,
            name=name,
            roll_no=roll_no,
            password=hashed_password,
            plain_password=password,
            session=session,
            superuser_id=current_user.id
        )
        
        db.session.add(student)
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='add_student',
            description=f'Added student: {name} (ID: {student_id}, Roll: {roll_no}, Session: {session})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True, 
            'message': f'Student {name} added successfully! Login ID: {student_id} (Student will use this ID to login)',
            'id': student.id,
            'student_id': student_id
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error adding student: {str(e)}'}), 500

@app.route('/delete_student_superuser/<int:student_id>', methods=['DELETE'])
@login_required
@role_required('superuser')
def delete_student_superuser(student_id):
    try:
        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        # Find the student (only students created by current superuser)
        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found'}), 404
        
        student_name = student.name
        student_roll = student.roll_no
        student_session = student.session
        
        # Check if student has any course assignments
        course_student_assignments = CourseStudentAssignment.query.filter_by(student_id=student.id).all()
        if course_student_assignments:
            course_names = []
            for csa in course_student_assignments:
                course_assignment = CourseAssignment.query.get(csa.course_assignment_id)
                if course_assignment:
                    course_names.append(course_assignment.course_name)
            return jsonify({
                'success': False, 
                'message': f'Cannot delete student. They are assigned to {len(course_student_assignments)} course(s): {", ".join(course_names)}. Please remove course assignments first.'
            }), 400
        
        # Delete related quiz results
        StudentQuizResult.query.filter_by(student_id=student_id).delete()
        
        # Delete the student
        db.session.delete(student)
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='delete_student',
            description=f'Deleted student: {student_name} (Roll: {student_roll}, Session: {student_session})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({'success': True, 'message': f'Student {student_name} deleted successfully'})
        
    except Exception as e:
        print(f"DEBUG: Exception in delete_student_superuser: {str(e)}")
        print(f"DEBUG: Exception type: {type(e)}")
        import traceback
        print(f"DEBUG: Traceback: {traceback.format_exc()}")
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error deleting student: {str(e)}'}), 500

@app.route('/update_student_superuser/<int:student_id>', methods=['PUT'])
@login_required
@role_required('superuser')
def update_student_superuser(student_id):
    try:
        data = request.get_json() if request.is_json else request.form
        name = data.get('name')
        roll_no = data.get('roll_no')
        password = data.get('password', None)

        if not name or not roll_no:
            return jsonify({'success': False, 'message': 'Name and Roll No are required'}), 400

        # Determine superuser id consistently
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])
        else:
            superuser_id = int(current_user.id)

        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found'}), 404

        # Ensure roll_no unique within same session for this superuser
        existing = Student.query.filter(
            Student.roll_no == roll_no,
            Student.session == student.session,
            Student.superuser_id == superuser_id,
            Student.id != student_id
        ).first()
        if existing:
            return jsonify({'success': False, 'message': f'Roll number {roll_no} already exists in session {student.session}'}), 400

        student.name = name
        student.roll_no = roll_no
        if password and password.strip():
            student.password = bcrypt.generate_password_hash(password).decode('utf-8')
            student.plain_password = password

        db.session.commit()

        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='update_student',
            description=f'Updated student: {student.name} (Roll: {student.roll_no}, Session: {student.session})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()

        return jsonify({'success': True, 'message': 'Student updated successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error updating student: {str(e)}'}), 500

@app.route('/api/superuser/student/<int:student_id>', methods=['GET'])
@login_required
@role_required('superuser')
def get_superuser_student(student_id):
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])
        else:
            superuser_id = int(current_user.id)

        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found'}), 404

        return jsonify({
            'success': True,
            'student': {
                'id': student.id,
                'name': student.name,
                'roll_no': student.roll_no,
                'plain_password': student.plain_password or 'N/A',
                'session': student.session
            }
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error fetching student: {str(e)}'}), 500

@app.route('/api/teachers')
@login_required
@role_required('superuser')
def get_teachers():
    teachers = Teacher.query.filter_by(superuser_id=current_user.id).all()
    return jsonify([{
        'id': t.id,
        'name': t.name,
        'email': t.email,
        'created_at': t.created_at.isoformat(),
        'student_count': User.query.filter_by(teacher_id=t.id).count(),
        'plain_password': t.plain_password  # Include plain password for display
    } for t in teachers])

@app.route('/api/activities')
@login_required
@role_required('superuser')
def get_activities():
    activities = ActivityLog.query.order_by(ActivityLog.created_at.desc()).limit(100).all()
    return jsonify([{
        'id': a.id,
        'user_name': a.user.name if a.user else 'Unknown User',
        'user_role': a.user.role if a.user else 'unknown',
        'action': a.activity_type,
        'description': a.description,
        'timestamp': a.created_at.isoformat(),
        'ip_address': a.ip_address
    } for a in activities])

@app.route('/api/superuser/statistics')
@login_required
@role_required('superuser')
def get_statistics():
    """Get system statistics for superuser dashboard"""
    try:
        # Count totals
        total_teachers = User.query.filter_by(role='teacher').count()
        total_students = User.query.filter_by(role='student').count()
        total_documents = Document.query.count()
        total_quizzes = Quiz.query.count()
        total_quiz_results = QuizResult.query.count()
        
        # Recent activity counts (last 7 days)
        from datetime import datetime, timedelta
        week_ago = datetime.utcnow() - timedelta(days=7)
        recent_logins = ActivityLog.query.filter(
            ActivityLog.activity_type == 'login',
            ActivityLog.created_at >= week_ago
        ).count()
        
        recent_documents = Document.query.filter(
            Document.created_at >= week_ago
        ).count()
        
        recent_quizzes = Quiz.query.filter(
            Quiz.created_at >= week_ago
        ).count()
        
        # Average quiz scores
        avg_score = db.session.query(db.func.avg(QuizResult.score)).scalar() or 0
        
        return jsonify({
            'success': True,
            'statistics': {
                'totals': {
                    'teachers': total_teachers,
                    'students': total_students,
                    'documents': total_documents,
                    'quizzes': total_quizzes,
                    'quiz_submissions': total_quiz_results
                },
                'recent': {
                    'logins': recent_logins,
                    'documents': recent_documents,
                    'quizzes': recent_quizzes
                },
                'performance': {
                    'average_score': round(avg_score, 1)
                }
            }
        })
    except Exception as e:
        print(f"Error in get_student_quizzes: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/statistics')
@login_required
@role_required('teacher')
def get_teacher_statistics():
    """Get statistics for teacher dashboard"""
    try:
        # Get current teacher ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
        else:
            teacher_id = int(current_user.id)  # Direct integer ID
        
        # Get students from course assignments
        students_count = db.session.query(Student).join(
            CourseStudentAssignment, Student.id == CourseStudentAssignment.student_id
        ).join(
            CourseAssignment, CourseStudentAssignment.course_assignment_id == CourseAssignment.id
        ).filter(
            CourseAssignment.teacher_id == teacher_id
        ).distinct().count()
        
        # Get teacher's documents count
        documents_count = Document.query.filter_by(teacher_id=teacher_id).count()
        
        # Get teacher's quizzes count
        quizzes_count = Quiz.query.filter_by(created_by=teacher_id).count()

        # Get quiz submissions count for this teacher's quizzes
        quiz_submissions_count = db.session.query(StudentQuizResult).join(
            Quiz, StudentQuizResult.quiz_id == Quiz.id
        ).filter(
            Quiz.created_by == teacher_id
        ).count()

        # Get assignments created by this teacher
        assignments_count = Assignment.query.filter_by(teacher_id=teacher_id).count()
        
        return jsonify({
            'success': True,
            'statistics': {
                'students': students_count,
                'documents': documents_count,
                'quizzes': quizzes_count,
                'quiz_submissions': quiz_submissions_count,
                'assignments': assignments_count
            }
        })
    except Exception as e:
        print(f"Error in get_student_quizzes: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/documents')
@login_required
@role_required('teacher')
def get_teacher_documents():
    """Get documents for teacher dashboard"""
    try:
        # Get current teacher ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
        else:
            teacher_id = int(current_user.id)  # Direct integer ID
        
        # Get teacher's documents with course assignment information
        documents = db.session.query(Document, CourseAssignment).join(
            CourseAssignment, Document.course_assignment_id == CourseAssignment.id, isouter=True
        ).filter(Document.teacher_id == teacher_id).order_by(Document.uploaded_at.desc()).all()
        
        # Group documents by session and course
        documents_by_session_course = {}
        for doc, course_assignment in documents:
            session = doc.session or 'No Session'
            course_name = course_assignment.course_name if course_assignment else 'No Course'
            
            # Create a unique key for session-course combination
            session_course_key = f"{session}_{course_name}"
            
            if session_course_key not in documents_by_session_course:
                documents_by_session_course[session_course_key] = {
                    'session': session,
                    'course': course_name,
                    'documents': []
                }
            
            documents_by_session_course[session_course_key]['documents'].append({
                'id': doc.id,
                'title': doc.title,
                'original_filename': doc.original_filename,
                'uploaded_at': doc.uploaded_at.strftime('%Y-%m-%d %H:%M:%S'),
                'is_shared': doc.shared_with_students,
                'session': doc.session,
                'course_name': course_name
            })
        
        return jsonify({
            'success': True,
            'documents_by_session_course': documents_by_session_course
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/user-activity/<int:user_id>')
@login_required
@role_required('superuser')
def get_user_activity(user_id):
    """Get specific user's activity history"""
    try:
        user = User.query.get_or_404(user_id)
        activities = ActivityLog.query.filter_by(user_id=user_id).order_by(
            ActivityLog.created_at.desc()
        ).limit(50).all()
        
        return jsonify({
            'success': True,
            'user': {
                'id': user.id,
                'name': user.name,
                'email': user.email,
                'role': user.role
            },
            'activities': [{
                'action': activity.action,
                'description': activity.description,
                'timestamp': activity.timestamp.isoformat(),
                'ip_address': activity.ip_address
            } for activity in activities]
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

# Challan Management routes
@app.route('/api/superuser/students_challans')
@login_required
@role_required('superuser')
def get_students_challans():
    """Get all students with uploaded challans for the superuser"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        # Get students with uploaded challans from this superuser
        students_with_challans = Student.query.filter(
            Student.superuser_id == superuser_id,
            Student.challan_path.isnot(None)
        ).all()
        
        # Group challans by session
        sessions_data = {}
        for student in students_with_challans:
            session = student.session
            if session not in sessions_data:
                sessions_data[session] = []
            
            sessions_data[session].append({
                'id': student.id,
                'name': student.name,
                'roll_no': student.roll_no,
                'session': student.session,
                'challan_path': student.challan_path,
                'challan_url': f"/uploads/{student.challan_path}",
                'upload_date': student.challan_upload_date.strftime('%Y-%m-%d %H:%M:%S') if student.challan_upload_date else None,
                'is_verified': student.is_verified,
                'profile_picture': f"/uploads/{student.profile_picture}" if student.profile_picture else None
            })
        
        # Sort sessions for consistent display
        sorted_sessions = dict(sorted(sessions_data.items()))
        
        return jsonify({
            'success': True,
            'sessions': sorted_sessions
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/verify_student/<int:student_id>', methods=['POST'])
@login_required
@role_required('superuser')
def verify_student(student_id):
    """Verify a student's challan"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        # Get the student and verify they belong to this superuser
        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found'}), 404
        
        if not student.challan_path:
            return jsonify({'success': False, 'message': 'Student has not uploaded a challan'}), 400
        
        # Mark student as verified
        student.is_verified = True
        db.session.commit()
        
        # Log the activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='Student Verification',
            description=f'Superuser verified student {student.name} (ID: {student.id})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Student {student.name} has been verified successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/verified_students')
@login_required
@role_required('superuser')
def get_verified_students():
    """Get all verified students for the superuser grouped by session"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        # Get verified students from this superuser
        verified_students = Student.query.filter(
            Student.superuser_id == superuser_id,
            Student.is_verified == True
        ).all()
        
        # Group verified students by session
        sessions_data = {}
        for student in verified_students:
            session = student.session
            if session not in sessions_data:
                sessions_data[session] = []
            
            sessions_data[session].append({
                'id': student.id,
                'name': student.name,
                'roll_no': student.roll_no,
                'session': student.session,
                'challan_path': student.challan_path,
                'challan_url': f"/uploads/{student.challan_path}" if student.challan_path else None,
                'upload_date': student.challan_upload_date.strftime('%Y-%m-%d %H:%M:%S') if student.challan_upload_date else None,
                'profile_picture': f"/uploads/{student.profile_picture}" if student.profile_picture else None
            })
        
        # Sort sessions for consistent display
        sorted_sessions = dict(sorted(sessions_data.items()))
        
        return jsonify({
            'success': True,
            'sessions': sorted_sessions
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/verified_students_not_enrolled/<int:course_id>')
@login_required
@role_required('superuser')
def get_verified_students_not_enrolled(course_id):
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])
        else:
            superuser_id = int(current_user.id)

        course = CourseAssignment.query.filter_by(id=course_id, superuser_id=superuser_id).first()
        if not course:
            return jsonify({'success': False, 'message': 'Course assignment not found'}), 404

        assigned_student_ids = set(
            s.student_id for s in CourseStudentAssignment.query.filter_by(course_assignment_id=course_id).all()
        )

        students = Student.query.filter(
            Student.superuser_id == superuser_id,
            Student.session == course.session,
            Student.is_verified == True
        ).all()

        eligible = [
            {
                'id': s.id,
                'name': s.name,
                'roll_no': s.roll_no
            }
            for s in students if s.id not in assigned_student_ids
        ]

        return jsonify({'success': True, 'students': eligible})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/add_student_to_course', methods=['POST'])
@login_required
@role_required('superuser')
def add_student_to_course():
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])
        else:
            superuser_id = int(current_user.id)

        data = request.get_json() or request.form
        course_id = data.get('course_id')
        student_id = data.get('student_id')

        if not course_id or not student_id:
            return jsonify({'success': False, 'message': 'course_id and student_id are required'}), 400

        course_id = int(course_id)
        student_id = int(student_id)

        course = CourseAssignment.query.filter_by(id=course_id, superuser_id=superuser_id).first()
        if not course:
            return jsonify({'success': False, 'message': 'Course assignment not found'}), 404

        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found'}), 404

        if not getattr(student, 'is_verified', False):
            return jsonify({'success': False, 'message': 'Student is not verified'}), 400

        if student.session != course.session:
            return jsonify({'success': False, 'message': 'Student session does not match course session'}), 400

        exists = CourseStudentAssignment.query.filter_by(course_assignment_id=course_id, student_id=student_id).first()
        if exists:
            return jsonify({'success': False, 'message': 'Student already enrolled in this course'}), 400

        assignment = CourseStudentAssignment(course_assignment_id=course_id, student_id=student_id)
        db.session.add(assignment)
        db.session.commit()

        notification = Notification(
            teacher_id=course.teacher_id,
            course_assignment_id=course_id,
            message=f'New student added to course: {student.name} ({student.roll_no})',
            is_read=False
        )
        db.session.add(notification)
        db.session.commit()

        activity = ActivityLog(
            user_id=superuser_id,
            activity_type='course_student_add',
            description=f'Added student {student.name} to course "{course.course_name}"',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()

        return jsonify({'success': True, 'message': 'Student added to course successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/superuser/download_challan/<int:student_id>')
@login_required
@role_required('superuser')
def download_challan(student_id):
    """Download a student's challan"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        # Get the student and verify they belong to this superuser
        student = Student.query.filter_by(id=student_id, superuser_id=superuser_id).first()
        if not student:
            return jsonify({'success': False, 'message': 'Student not found or access denied'}), 404
        
        if not student.challan_path:
            return jsonify({'success': False, 'message': 'No challan available for this student'}), 404
        
        # Construct the full file path
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], student.challan_path)
        
        # Check if file exists
        if not os.path.exists(file_path):
            return jsonify({'success': False, 'message': 'Challan file not found'}), 404
        
        # Generate a meaningful filename for download
        filename = f"{student.name}_{student.roll_no}_challan.pdf"
        
        return send_file(file_path, as_attachment=True, download_name=filename)
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

# Superuser Management routes
@app.route('/api/superuser/list')
@login_required
@role_required('superuser')
def list_superusers():
    """Get all superusers for management"""
    try:
        superusers = Superuser.query.all()
        superusers_data = []
        
        for su in superusers:
            superusers_data.append({
                'id': su.id,
                'superuser_id': su.superuser_id,
                'name': su.name,
                'department': su.department,
                'created_at': su.created_at.strftime('%Y-%m-%d %H:%M') if hasattr(su, 'created_at') and su.created_at else 'N/A'
            })
        
        return jsonify({'success': True, 'superusers': superusers_data})
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/add_superuser', methods=['POST'])
@login_required
@role_required('superuser')
def add_superuser():
    """Add a new superuser"""
    try:
        data = request.get_json() if request.is_json else request.form
        superuser_id = data.get('superuser_id')
        name = data.get('name')
        department = data.get('department')
        password = data.get('password')
        
        # Validate input data
        if not all([superuser_id, name, department, password]):
            error_msg = 'All fields (ID, name, department, password) are required'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('superuser_dashboard'))
        
        # Validate superuser_id format (XX-##)
        import re
        if not re.match(r'^[A-Z]{2}-\d{2}$', superuser_id):
            error_msg = 'Superuser ID must be in format XX-## (e.g., HD-01)'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('superuser_dashboard'))
        
        # Check if superuser_id already exists
        if Superuser.query.filter_by(superuser_id=superuser_id).first():
            error_msg = f'Superuser ID {superuser_id} already exists'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('superuser_dashboard'))
        
        # Create new superuser
        hashed_password = bcrypt.generate_password_hash(password).decode('utf-8')
        superuser = Superuser(
            superuser_id=superuser_id,
            name=name,
            department=department,
            password=hashed_password
        )
        
        db.session.add(superuser)
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='add_superuser',
            description=f'Added superuser: {name} ({superuser_id}) - {department}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        if request.is_json:
            return jsonify({
                'success': True, 
                'message': f'Superuser {superuser_id} added successfully',
                'superuser_id': superuser.id
            })
        else:
            flash(f'Superuser {superuser_id} added successfully', 'success')
            return redirect(url_for('superuser_dashboard'))
            
    except Exception as e:
        db.session.rollback()
        error_msg = f'Error adding superuser: {str(e)}'
        if request.is_json:
            return jsonify({'success': False, 'message': error_msg}), 500
        else:
            flash(error_msg, 'error')
            return redirect(url_for('superuser_dashboard'))

@app.route('/delete_superuser/<int:superuser_id>', methods=['DELETE'])
@login_required
@role_required('superuser')
def delete_superuser(superuser_id):
    """Delete a superuser"""
    try:
        # Find the superuser
        superuser = Superuser.query.get(superuser_id)
        if not superuser:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        
        # Prevent self-deletion
        if superuser.id == current_user.id:
            return jsonify({'success': False, 'message': 'Cannot delete your own account'}), 400
        
        superuser_name = superuser.name
        superuser_custom_id = superuser.superuser_id
        
        # Check if superuser has teachers or students
        teacher_count = Teacher.query.filter_by(superuser_id=superuser.id).count()
        student_count = Student.query.filter_by(superuser_id=superuser.id).count()
        
        if teacher_count > 0 or student_count > 0:
            return jsonify({
                'success': False, 
                'message': f'Cannot delete superuser. They have {teacher_count} teacher(s) and {student_count} student(s) assigned. Please reassign or remove them first.'
            }), 400
        
        # Delete the superuser
        db.session.delete(superuser)
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='delete_superuser',
            description=f'Deleted superuser: {superuser_name} ({superuser_custom_id})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({'success': True, 'message': f'Superuser {superuser_custom_id} deleted successfully'})
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

# Course Assignment routes
@app.route('/get_available_sessions')
@login_required
@role_required('superuser')
def get_available_sessions():
    """Get all sessions available for course assignment"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        current_superuser = db.session.get(Superuser, superuser_id)
        if not current_superuser:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        
        # Get unique sessions from students belonging to this superuser only
        sessions_with_students = db.session.query(Student.session).filter(
            Student.session.isnot(None),
            Student.superuser_id == current_superuser.id
        ).distinct().all()
        sessions_with_students = [session[0] for session in sessions_with_students]
        
        # Sort sessions for better user experience
        sessions_with_students.sort()
        
        return jsonify({
            'success': True,
            'sessions': sessions_with_students
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_teachers_for_session/<session>')
@login_required
@role_required('superuser')
def get_teachers_for_session(session):
    """Get teachers from the current superuser's department"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        current_superuser = db.session.get(Superuser, superuser_id)
        if not current_superuser:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        
        # Get teachers from the same superuser (department)
        teachers = Teacher.query.filter_by(superuser_id=current_superuser.id).all()
        
        teachers_data = [{
            'id': teacher.id,
            'name': f"T{teacher.id:03d} - {teacher.name}"
        } for teacher in teachers]
        
        return jsonify({
            'success': True,
            'teachers': teachers_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_students_for_session/<session>')
@login_required
@role_required('superuser')
def get_students_for_session(session):
    """Get all students from the selected session"""
    try:
        # Get current superuser - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        current_superuser = db.session.get(Superuser, superuser_id)
        if not current_superuser:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        
        # Get only verified students from the same superuser and session
        students = Student.query.filter_by(
            session=session, 
            superuser_id=current_superuser.id,
            is_verified=True
        ).all()
        
        students_data = [{
            'id': student.id,
            'name': student.name,
            'roll_no': student.roll_no
        } for student in students]
        
        return jsonify({
            'success': True,
            'students': students_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/assign_course', methods=['POST'])
@login_required
@role_required('superuser')
def assign_course():
    """Assign a course to a teacher and students"""
    try:
        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        data = request.get_json()
        course_name = data.get('course_name')
        session = data.get('session')
        teacher_id = data.get('teacher_id')
        student_ids = data.get('student_ids', [])
        
        if not all([course_name, session, teacher_id, student_ids]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400
        
        # Check if course already exists for this session
        existing_course = CourseAssignment.query.filter_by(
            course_name=course_name,
            session=session
        ).first()
        
        if existing_course:
            return jsonify({'success': False, 'message': 'Course already exists for this session'}), 400
        
        # Create course assignment
        course_assignment = CourseAssignment(
            course_name=course_name,
            session=session,
            teacher_id=teacher_id,
            superuser_id=superuser_id
        )
        
        db.session.add(course_assignment)
        db.session.flush()  # Get the ID
        
        # Create student assignments
        for student_id in student_ids:
            student_assignment = CourseStudentAssignment(
                course_assignment_id=course_assignment.id,
                student_id=student_id
            )
            db.session.add(student_assignment)
        
        db.session.commit()
        
        # Create notification for the teacher
        notification_message = "You have been assigned this course."
        notification = Notification(
            teacher_id=teacher_id,
            course_assignment_id=course_assignment.id,
            message=notification_message,
            is_read=False
        )
        db.session.add(notification)
        
        # Log activity
        activity = ActivityLog(
            user_id=superuser_id,
            activity_type='course_assignment',
            description=f'Assigned course "{course_name}" to teacher and {len(student_ids)} students',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Course "{course_name}" assigned successfully',
            'course_id': course_assignment.id
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_assigned_courses')
@login_required
@role_required('superuser')
def get_assigned_courses():
    """Get all courses assigned by the current superuser"""
    try:
        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
        
        courses = db.session.query(
            CourseAssignment,
            Teacher.name.label('teacher_name'),
            db.func.count(CourseStudentAssignment.student_id).label('student_count')
        ).join(
            Teacher, CourseAssignment.teacher_id == Teacher.id
        ).outerjoin(
            CourseStudentAssignment, CourseAssignment.id == CourseStudentAssignment.course_assignment_id
        ).filter(
            CourseAssignment.superuser_id == superuser_id
        ).group_by(CourseAssignment.id).all()
        
        courses_data = [{
            'id': course.CourseAssignment.id,
            'course_name': course.CourseAssignment.course_name,
            'session': course.CourseAssignment.session,
            'teacher_name': course.teacher_name,
            'student_count': course.student_count,
            'created_at': course.CourseAssignment.created_at.isoformat()
        } for course in courses]
        
        return jsonify({
            'success': True,
            'courses': courses_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/delete_course_assignment/<int:course_id>', methods=['DELETE'])
@login_required
@role_required('superuser')
def delete_course_assignment(course_id):
    """Delete a course assignment"""
    try:
        # Get current superuser ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])  # Remove 'su_' prefix
        else:
            superuser_id = int(current_user.id)  # Direct integer ID
            
        course = CourseAssignment.query.filter_by(
            id=course_id,
            superuser_id=superuser_id
        ).first()
        
        if not course:
            return jsonify({'success': False, 'message': 'Course assignment not found'}), 404
        
        # Delete notifications first
        Notification.query.filter_by(course_assignment_id=course_id).delete()
        
        # Delete student assignments
        CourseStudentAssignment.query.filter_by(course_assignment_id=course_id).delete()
        
        # Delete course assignment
        course_name = course.course_name
        db.session.delete(course)
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=superuser_id,
            activity_type='course_deletion',
            description=f'Deleted course assignment "{course_name}"',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Course assignment "{course_name}" deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/update_course_assignment/<int:course_id>', methods=['PUT', 'POST'])
@login_required
@role_required('superuser')
def update_course_assignment(course_id):
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('su_'):
            superuser_id = int(current_user.id[3:])
        else:
            superuser_id = int(current_user.id)

        data = request.get_json() or request.form
        course_name = data.get('course_name')
        session_str = data.get('session')
        teacher_id = data.get('teacher_id')

        if not all([course_name, session_str, teacher_id]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400

        course = CourseAssignment.query.filter_by(id=course_id, superuser_id=superuser_id).first()
        if not course:
            return jsonify({'success': False, 'message': 'Course assignment not found'}), 404

        duplicate = CourseAssignment.query.filter(
            CourseAssignment.id != course_id,
            CourseAssignment.course_name == course_name,
            CourseAssignment.session == session_str,
            CourseAssignment.superuser_id == superuser_id
        ).first()
        if duplicate:
            return jsonify({'success': False, 'message': 'Course with same name and session already exists'}), 400

        previous_teacher_id = course.teacher_id
        course.course_name = course_name
        course.session = session_str
        course.teacher_id = int(teacher_id)
        db.session.commit()

        if previous_teacher_id != int(teacher_id):
            Notification.query.filter_by(course_assignment_id=course_id).delete()
            db.session.commit()
            notification = Notification(
                teacher_id=int(teacher_id),
                course_assignment_id=course_id,
                message='Course assignment updated',
                is_read=False
            )
            db.session.add(notification)
            db.session.commit()

        activity = ActivityLog(
            user_id=superuser_id,
            activity_type='course_update',
            description=f'Updated course assignment "{course_name}"',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()

        return jsonify({'success': True, 'message': 'Course assignment updated successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

# Notification routes
@app.route('/test_notifications')
def test_notifications():
    """Test route for notifications without authentication"""
    print("Test notifications route called")  # Debug log
    return jsonify([
        {
            'id': 1,
            'message': 'Test notification 1',
            'course_name': 'Test Course',
            'created_at': '2024-01-01T10:00:00'
        },
        {
            'id': 2,
            'message': 'Test notification 2',
            'course_name': 'Another Course',
            'created_at': '2024-01-01T11:00:00'
        }
    ])

@app.route('/get_teacher_notifications')
@login_required
@role_required('teacher')
def get_teacher_notifications():
    """Get unread notifications for the current teacher"""
    print(f"get_teacher_notifications called for user: {current_user}")  # Debug log
    print(f"Current user ID: {current_user.id}, type: {type(current_user.id)}")  # Debug log
    try:
        # Get current teacher ID - handle both string and integer formats
        user_id_str = str(current_user.id)
        if user_id_str.startswith('teacher_'):
            teacher_id = int(user_id_str[8:])  # Remove 'teacher_' prefix
        else:
            # Direct integer ID (current case)
            teacher_id = int(current_user.id)
        
        print(f"Extracted teacher_id: {teacher_id}")  # Debug log
        
        # Get unread notifications for this teacher
        notifications = Notification.query.filter_by(
            teacher_id=teacher_id,
            is_read=False
        ).order_by(Notification.created_at.desc()).all()
        
        print(f"Found {len(notifications)} unread notifications")  # Debug log
        
        # Also check all notifications for this teacher for debugging
        all_notifications = Notification.query.filter_by(teacher_id=teacher_id).all()
        print(f"Total notifications for teacher {teacher_id}: {len(all_notifications)}")
        
        notifications_data = []
        for i, notification in enumerate(notifications):
            try:
                print(f"Processing notification {i+1}: ID={notification.id}, course_assignment_id={notification.course_assignment_id}")
                
                course_name = 'Unknown Course'
                if notification.course_assignment:
                    course_name = notification.course_assignment.course_name
                    print(f"Course name: {course_name}")
                else:
                    print(f"No course assignment found for notification {notification.id}")
                
                notification_data = {
                    'id': notification.id,
                    'message': notification.message,
                    'course_name': course_name,
                    'created_at': notification.created_at.isoformat()
                }
                notifications_data.append(notification_data)
                print(f"Added notification data: {notification_data}")
                
            except Exception as e:
                print(f"Error processing notification {notification.id}: {e}")
                import traceback
                traceback.print_exc()
                # Skip this notification but continue with others
                continue
        
        print(f"Final notifications_data: {notifications_data}")
        
        response_data = {
            'success': True,
            'notifications': notifications_data,
            'unread_count': len(notifications_data)
        }
        print(f"Returning response: {response_data}")
        
        return jsonify(response_data)
        
    except Exception as e:
        print(f"Error in get_teacher_notifications: {e}")  # Debug log
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_student_notifications')
@login_required
@role_required('student')
def get_student_notifications():
    try:
        user_id_str = str(current_user.id)
        student_id = int(user_id_str[8:]) if user_id_str.startswith('student_') else int(current_user.id)
        notifications = StudentNotification.query.filter_by(student_id=student_id, is_read=False).order_by(StudentNotification.created_at.desc()).all()
        notifications_data = []
        for n in notifications:
            course_name = None
            if n.course_assignment_id:
                ca = db.session.get(CourseAssignment, n.course_assignment_id)
                course_name = getattr(ca, 'course_name', None)
            notifications_data.append({
                'id': n.id,
                'message': n.message,
                'course_name': course_name,
                'created_at': n.created_at.isoformat()
            })
        return jsonify({'success': True, 'notifications': notifications_data, 'unread_count': len(notifications_data)})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/mark_student_notification_read/<int:notification_id>', methods=['POST'])
@login_required
@role_required('student')
def mark_student_notification_read(notification_id):
    try:
        user_id_str = str(current_user.id)
        student_id = int(user_id_str[8:]) if user_id_str.startswith('student_') else int(current_user.id)
        n = StudentNotification.query.filter_by(id=notification_id, student_id=student_id).first()
        if not n:
            return jsonify({'success': False, 'message': 'Notification not found'}), 404
        n.is_read = True
        n.read_at = datetime.utcnow()
        db.session.commit()
        return jsonify({'success': True, 'message': 'Notification marked as read'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/mark_notification_read/<int:notification_id>', methods=['POST'])
@login_required
@role_required('teacher')
def mark_notification_read(notification_id):
    """Mark a notification as read"""
    try:
        # Get current teacher ID - handle both string and integer formats
        user_id_str = str(current_user.id)
        if user_id_str.startswith('teacher_'):
            teacher_id = int(user_id_str[8:])  # Remove 'teacher_' prefix
        else:
            # Direct integer ID (current case)
            teacher_id = int(current_user.id)
        
        # Find the notification
        notification = Notification.query.filter_by(
            id=notification_id,
            teacher_id=teacher_id
        ).first()
        
        if not notification:
            return jsonify({'success': False, 'message': 'Notification not found'}), 404
        
        # Mark as read
        notification.is_read = True
        notification.read_at = datetime.utcnow()
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Notification marked as read'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/create_announcement', methods=['POST'])
@login_required
@role_required('superuser')
def create_announcement():
    try:
        data = request.get_json() if request.is_json else request.form
        title = data.get('title')
        content = data.get('content')
        target = data.get('target')  # 'teachers', 'students', 'all'
        department = data.get('department') or (getattr(current_user, 'department', None))
        hod_name = data.get('hod_name') or (getattr(current_user, 'name', None))
        user_id_str = str(current_user.id)
        superuser_id = int(user_id_str[3:]) if user_id_str.startswith('su_') else int(current_user.id)
        if not content or not target:
            return jsonify({'success': False, 'message': 'Content and target are required'}), 400
        if target not in ('teachers', 'students', 'all'):
            return jsonify({'success': False, 'message': 'Invalid target'}), 400
        ann = Announcement(
            title=title,
            content=content,
            department=department,
            hod_name=hod_name,
            created_by=superuser_id,
            target=target
        )
        db.session.add(ann)
        db.session.flush()
        deliveries = []
        if target == 'teachers':
            teachers = Teacher.query.filter_by(superuser_id=superuser_id).all()
        elif target == 'students':
            teachers = []
        else:  # 'all'
            teachers = Teacher.query.all()
        for t in teachers:
            deliveries.append(AnnouncementDelivery(announcement_id=ann.id, recipient_type='teacher', teacher_id=t.id))

        if target == 'students':
            students = Student.query.filter_by(superuser_id=superuser_id).all()
        elif target == 'teachers':
            students = []
        else:  # 'all'
            students = Student.query.all()
        for s in students:
            deliveries.append(AnnouncementDelivery(announcement_id=ann.id, recipient_type='student', student_id=s.id))
        if deliveries:
            db.session.add_all(deliveries)
        db.session.commit()
        return jsonify({'success': True, 'message': 'Announcement created and delivered'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_teacher_announcements')
@login_required
@role_required('teacher')
def get_teacher_announcements():
    try:
        user_id_str = str(current_user.id)
        teacher_id = int(user_id_str[8:]) if user_id_str.startswith('teacher_') else int(current_user.id)
        deliveries = AnnouncementDelivery.query.filter_by(recipient_type='teacher', teacher_id=teacher_id, is_read=False).order_by(AnnouncementDelivery.created_at.desc()).all()
        results = []
        for d in deliveries:
            a = d.announcement
            results.append({
                'id': d.id,
                'title': a.title,
                'content': a.content,
                'department': a.department,
                'hod_name': a.hod_name,
                'created_at': a.created_at.isoformat()
            })
        return jsonify({'success': True, 'announcements': results, 'unread_count': len(results)})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/mark_announcement_read/<int:delivery_id>', methods=['POST'])
@login_required
@role_required('teacher')
def mark_announcement_read(delivery_id):
    try:
        user_id_str = str(current_user.id)
        teacher_id = int(user_id_str[8:]) if user_id_str.startswith('teacher_') else int(current_user.id)
        delivery = AnnouncementDelivery.query.filter_by(id=delivery_id, recipient_type='teacher', teacher_id=teacher_id).first()
        if not delivery:
            return jsonify({'success': False, 'message': 'Announcement not found'}), 404
        delivery.is_read = True
        delivery.read_at = datetime.utcnow()
        db.session.commit()
        return jsonify({'success': True})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_student_announcements')
@login_required
@role_required('student')
def get_student_announcements():
    try:
        user_id_str = str(current_user.id)
        student_id = int(user_id_str[8:]) if user_id_str.startswith('student_') else int(current_user.id)
        deliveries = AnnouncementDelivery.query.filter_by(recipient_type='student', student_id=student_id, is_read=False).order_by(AnnouncementDelivery.created_at.desc()).all()
        results = []
        for d in deliveries:
            a = d.announcement
            results.append({
                'id': d.id,
                'title': a.title,
                'content': a.content,
                'department': a.department,
                'hod_name': a.hod_name,
                'created_at': a.created_at.isoformat()
            })
        return jsonify({'success': True, 'announcements': results, 'unread_count': len(results)})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/mark_student_announcement_read/<int:delivery_id>', methods=['POST'])
@login_required
@role_required('student')
def mark_student_announcement_read(delivery_id):
    try:
        user_id_str = str(current_user.id)
        student_id = int(user_id_str[8:]) if user_id_str.startswith('student_') else int(current_user.id)
        delivery = AnnouncementDelivery.query.filter_by(id=delivery_id, recipient_type='student', student_id=student_id).first()
        if not delivery:
            return jsonify({'success': False, 'message': 'Announcement not found'}), 404
        delivery.is_read = True
        delivery.read_at = datetime.utcnow()
        db.session.commit()
        return jsonify({'success': True})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

# Admin routes
@app.route('/admin_dashboard')
@login_required
@role_required('admin')
def admin_dashboard():
    # Get all superusers for display
    superusers = Superuser.query.all()
    recent_activities = ActivityLog.query.order_by(ActivityLog.created_at.desc()).limit(10).all()
    
    return render_template('admin_dashboard.html', 
                         superusers=superusers,
                         activities=recent_activities)

@app.route('/admin/add_superuser', methods=['POST'])
@login_required
@role_required('admin')
def admin_add_superuser():
    try:
        data = request.get_json() if request.is_json else request.form
        superuser_id = data.get('superuser_id')
        name = data.get('name')
        department = data.get('department')
        password = data.get('password')
        
        # Validate input data
        if not all([superuser_id, name, department, password]):
            error_msg = 'All fields (ID, name, department, password) are required'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('admin_dashboard'))
        
        # Check if superuser ID already exists
        if Superuser.query.filter_by(superuser_id=superuser_id).first():
            error_msg = 'Superuser ID already exists'
            if request.is_json:
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, 'error')
                return redirect(url_for('admin_dashboard'))
        
        # Create new superuser
        hashed_password = bcrypt.generate_password_hash(password).decode('utf-8')
        superuser = Superuser(
            superuser_id=superuser_id,
            name=name,
            department=department,
            password=hashed_password,
            plain_password=password
        )
        
        db.session.add(superuser)
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='create_superuser',
            description=f'Admin {current_user.name} created superuser {name} (ID: {superuser_id})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        success_msg = f'Superuser {name} created successfully'
        if request.is_json:
            return jsonify({'success': True, 'message': success_msg})
        else:
            flash(success_msg, 'success')
            return redirect(url_for('admin_dashboard'))
            
    except Exception as e:
        db.session.rollback()
        error_msg = f'Error creating superuser: {str(e)}'
        if request.is_json:
            return jsonify({'success': False, 'message': error_msg}), 500
        else:
            flash(error_msg, 'error')
            return redirect(url_for('admin_dashboard'))

@app.route('/admin/get_superusers', methods=['GET'])
@login_required
@role_required('admin')
def admin_get_superusers():
    try:
        superusers = Superuser.query.all()
        superusers_data = []
        
        for su in superusers:
            try:
                local_tz = datetime.now().astimezone().tzinfo
            except:
                local_tz = None
            created_local = None
            try:
                if su.created_at:
                    dt = su.created_at
                    if local_tz:
                        dt = dt.replace(tzinfo=timezone.utc).astimezone(local_tz)
                    created_local = dt.strftime('%Y-%m-%d %H:%M:%S')
            except:
                created_local = su.created_at.strftime('%Y-%m-%d %H:%M:%S') if su.created_at else 'N/A'
            superusers_data.append({
                'id': su.id,
                'superuser_id': su.superuser_id,
                'name': su.name,
                'department': su.department,
                'created_at': su.created_at.strftime('%Y-%m-%d %H:%M:%S') if su.created_at else 'N/A',
                'created_at_local': created_local
                ,
                'password': su.plain_password or ''
            })
        
        return jsonify({'success': True, 'superusers': superusers_data})
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/admin/update_superuser/<int:superuser_db_id>', methods=['PUT'])
@login_required
@role_required('admin')
def admin_update_superuser(superuser_db_id):
    try:
        data = request.get_json() if request.is_json else request.form
        superuser_id = data.get('superuser_id')
        name = data.get('name')
        department = data.get('department')
        password = data.get('password', '')
        if not all([superuser_id, name, department]):
            return jsonify({'success': False, 'message': 'Login ID, name, and department are required'}), 400
        su = db.session.get(Superuser, superuser_db_id)
        if not su:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        if su.superuser_id != superuser_id:
            if Superuser.query.filter_by(superuser_id=superuser_id).first():
                return jsonify({'success': False, 'message': 'Superuser ID already exists'}), 400
        su.superuser_id = superuser_id
        su.name = name
        su.department = department
        if password and str(password).strip():
            su.password = bcrypt.generate_password_hash(password).decode('utf-8')
            su.plain_password = password
        db.session.commit()
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='update_superuser',
            description=f'Admin {getattr(current_user, "name", "")} updated superuser {su.name} (ID: {su.superuser_id})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        return jsonify({'success': True, 'message': 'Superuser updated successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error updating superuser: {str(e)}'}), 500

@app.route('/admin/delete_superuser/<int:superuser_db_id>', methods=['DELETE'])
@login_required
@role_required('admin')
def admin_delete_superuser(superuser_db_id):
    try:
        su = db.session.get(Superuser, superuser_db_id)
        if not su:
            return jsonify({'success': False, 'message': 'Superuser not found'}), 404
        teacher_count = db.session.query(Teacher).filter_by(superuser_id=su.id).count()
        student_count = db.session.query(Student).filter_by(superuser_id=su.id).count()
        course_count = db.session.query(CourseAssignment).filter_by(superuser_id=su.id).count()
        if (teacher_count or student_count or course_count):
            return jsonify({'success': False, 'message': 'Cannot delete: remove associated teachers/students/courses first'}), 400
        db.session.delete(su)
        db.session.commit()
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='delete_superuser',
            description=f'Admin {getattr(current_user, "name", "")} deleted superuser {su.name} (ID: {su.superuser_id})',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        return jsonify({'success': True, 'message': 'Superuser deleted'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error deleting superuser: {str(e)}'}), 500

# Teacher routes
@app.route('/teacher_dashboard')
@login_required
@role_required('teacher')
def teacher_dashboard():
    # Get current teacher ID - handle both string and integer IDs
    if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
        teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
    else:
        teacher_id = int(current_user.id)  # Direct integer ID
    
    # Get students from course assignments
    students = db.session.query(Student).join(
        CourseStudentAssignment, Student.id == CourseStudentAssignment.student_id
    ).join(
        CourseAssignment, CourseStudentAssignment.course_assignment_id == CourseAssignment.id
    ).filter(
        CourseAssignment.teacher_id == teacher_id
    ).distinct().all()
    
    # Get assigned courses for this teacher
    assigned_courses = db.session.query(CourseAssignment).filter(
        CourseAssignment.teacher_id == teacher_id
    ).all()
    
    quizzes = current_user.quizzes
    documents = current_user.documents
    
    # Get assignments created by this teacher
    assignments = db.session.query(Assignment).filter(
        Assignment.teacher_id == teacher_id
    ).all()
    
    # Debug logging
    print(f"DEBUG: Teacher ID: {teacher_id}")
    print(f"DEBUG: Found {len(assignments)} assignments for teacher {teacher_id}")
    for assignment in assignments:
        print(f"DEBUG: Assignment ID: {assignment.id}, Title: {assignment.title}, Teacher ID: {assignment.teacher_id}")
    
    # Group documents by session + course
    documents_by_session_course = {}
    for doc in documents:
        session = doc.session or 'No Session'
        
        # Get course name from course assignment
        course_name = 'No Course'
        if doc.course_assignment_id:
            course_assignment = CourseAssignment.query.get(doc.course_assignment_id)
            if course_assignment:
                course_name = course_assignment.course_name
        
        # Create session + course key (same format as API)
        session_course_key = f"{session}_{course_name}"
        
        if session_course_key not in documents_by_session_course:
            documents_by_session_course[session_course_key] = {
                'session': session,
                'course': course_name,
                'documents': []
            }
        documents_by_session_course[session_course_key]['documents'].append(doc)
    
    # Calculate document count and assignments count
    total_documents = len(documents)
    total_assignments = len(assignments)
    print(f"DEBUG: Total assignments count: {total_assignments}")
    
    return render_template('teacher_dashboard.html', 
                         students=students, 
                         quizzes=quizzes, 
                         documents=documents,
                         documents_by_session_course=documents_by_session_course,
                         total_documents=total_documents,
                         total_assignments=total_assignments,
                         assigned_courses=assigned_courses)

@app.route('/upload_document', methods=['POST'])
@login_required
@role_required('teacher')
def upload_document():
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': 'No file selected'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'message': 'No file selected'}), 400
    
    # Get session, title, and course assignment ID from form
    selected_session = request.form.get('session')
    document_title = request.form.get('title')
    course_assignment_id = request.form.get('course_assignment_id')
    
    if not selected_session:
        return jsonify({'success': False, 'message': 'Please select a session'}), 400
    
    if not document_title:
        return jsonify({'success': False, 'message': 'Please enter a document title'}), 400
    
    if not course_assignment_id:
        return jsonify({'success': False, 'message': 'Please select a subject'}), 400
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
        filename = timestamp + filename
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(file_path)
        
        # Extract text content
        content = extract_text_from_file(file_path, file.filename)
        
        # Validate content extraction
        if content.startswith('Error extracting text') or content.startswith('Unsupported file format'):
            return jsonify({
                'success': False, 
                'message': f'Failed to extract text from document: {content}'
            }), 400
        
        if not content.strip() or len(content.strip()) < 10:
            return jsonify({
                'success': False, 
                'message': 'Document appears to be empty or contains insufficient text content. Please ensure the document contains readable text.'
            }), 400
        
        print(f"DEBUG: Successfully extracted {len(content)} characters from {file.filename}")
        
        # Verify the course assignment belongs to this teacher
        course_assignment = CourseAssignment.query.filter_by(
            id=course_assignment_id,
            teacher_id=current_user.id,
            session=selected_session
        ).first()
        
        if not course_assignment:
            return jsonify({'success': False, 'message': 'Invalid course assignment selected'}), 400
        
        # Save document to database
        document = Document(
            filename=filename,
            original_filename=file.filename,
            file_path=file_path,
            content=content,
            title=document_title,
            session=selected_session,
            course_assignment_id=course_assignment.id,
            teacher_id=current_user.id  # Use teacher_id for teacher uploads
        )
        
        db.session.add(document)
        db.session.commit()
        
        # Check if quiz generation is requested
        generate_quiz_flag = request.form.get('generateQuiz') == 'on'
        quiz_id = None
        
        if generate_quiz_flag:
            num_questions = int(request.form.get('numQuestions', 5))
            quiz_title = f'Quiz from {file.filename}'
            
            # Generate quiz questions from document content
            questions_data = generate_questions_from_text(content, num_questions)
            
            # Create quiz
            quiz = Quiz(
                title=quiz_title,
                description=f'Auto-generated quiz from {file.filename}',
                teacher_id=current_user.id,
                document_id=document.id
            )
            
            db.session.add(quiz)
            db.session.flush()  # Get quiz ID
            
            # Add questions
            for q_data in questions_data:
                question = Question(
                    quiz_id=quiz.id,
                    question_text=q_data['question'],
                    question_type=q_data['type'],
                    option_a=q_data.get('option_a'),
                    option_b=q_data.get('option_b'),
                    option_c=q_data.get('option_c'),
                    option_d=q_data.get('option_d'),
                    correct_answer=q_data['correct_answer'],
                    points=q_data.get('points', 1)
                )
                db.session.add(question)
            
            db.session.commit()
            quiz_id = quiz.id
            
            # Log quiz generation activity
            activity = ActivityLog(
                user_id=current_user.id,
                activity_type='generate_quiz',
                description=f'Generated quiz: {quiz_title} with {num_questions} questions',
                ip_address=request.remote_addr
            )
            db.session.add(activity)
        
        # Log document upload activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='upload_document',
            description=f'Uploaded document: {file.filename}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        response_data = {
            'success': True,
            'message': 'Document uploaded successfully',
            'document_id': document.id
        }
        
        if quiz_id:
            response_data['quiz_generated'] = True
            response_data['quiz_id'] = quiz_id
            response_data['message'] = 'Document uploaded and quiz generated successfully'
        
        return jsonify(response_data)
    
    return jsonify({'success': False, 'message': 'Invalid file type'}), 400

@app.route('/api/upload_quiz_documents', methods=['POST'])
@login_required
@role_required('teacher')
def upload_quiz_documents():
    if 'documents' not in request.files:
        return jsonify({'success': False, 'message': 'No files selected'}), 400
    
    files = request.files.getlist('documents')
    if not files or all(file.filename == '' for file in files):
        return jsonify({'success': False, 'message': 'No files selected'}), 400
    
    # Get course assignment ID if provided
    course_assignment_id = request.form.get('course_assignment_id')
    
    uploaded_documents = []
    errors = []
    
    for file in files:
        if file and file.filename != '':
            if allowed_file(file.filename):
                try:
                    filename = secure_filename(file.filename)
                    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
                    filename = timestamp + filename
                    file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                    file.save(file_path)
                    
                    # Extract text content
                    content = extract_text_from_file(file_path, file.filename)
                    
                    # Validate content extraction
                    if content.startswith('Error extracting text') or content.startswith('Unsupported file format'):
                        errors.append(f'{file.filename}: Failed to extract text - {content}')
                        os.remove(file_path)  # Clean up the file
                        continue
                    
                    if not content.strip() or len(content.strip()) < 10:
                        errors.append(f'{file.filename}: Document appears to be empty or contains insufficient text content')
                        os.remove(file_path)  # Clean up the file
                        continue
                    
                    # Create a temporary document record for quiz generation
                    # We'll use a simplified approach - store the document temporarily
                    document = Document(
                        filename=filename,
                        original_filename=file.filename,
                        file_path=file_path,
                        content=content,
                        title=file.filename,  # Use filename as title for quiz documents
                        session='temp',  # Temporary session for quiz documents
                        course_assignment_id=course_assignment_id if course_assignment_id else None,
                        teacher_id=current_user.id,
                        uploaded_at=datetime.utcnow()
                    )
                    
                    db.session.add(document)
                    db.session.flush()  # Get the document ID
                    
                    uploaded_documents.append({
                        'id': document.id,
                        'name': file.filename,
                        'size': os.path.getsize(file_path),
                        'content': content
                    })
                    
                except Exception as e:
                    errors.append(f'{file.filename}: Error processing file - {str(e)}')
                    # Clean up file if it was saved
                    try:
                        if 'file_path' in locals():
                            os.remove(file_path)
                    except:
                        pass
            else:
                errors.append(f'{file.filename}: Invalid file type. Supported formats: PDF, DOC, DOCX, TXT')
    
    if uploaded_documents:
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='upload_quiz_documents',
            description=f'Uploaded {len(uploaded_documents)} documents for quiz generation',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        response_data = {
            'success': True,
            'message': f'{len(uploaded_documents)} document(s) uploaded successfully',
            'documents': uploaded_documents
        }
        
        if errors:
            response_data['warnings'] = errors
            
        return jsonify(response_data)
    else:
        db.session.rollback()
        return jsonify({
            'success': False, 
            'message': 'No documents could be uploaded successfully',
            'errors': errors
        }), 400

@app.route('/toggle_document_sharing/<int:document_id>', methods=['POST'])
@login_required
@role_required('teacher')
def toggle_document_sharing(document_id):
    document = Document.query.get_or_404(document_id)
    
    # Ensure the teacher owns this document
    if document.teacher_id != current_user.id:
        return jsonify({'success': False, 'message': 'Access denied'}), 403
    
    # Toggle sharing status
    document.shared_with_students = not document.shared_with_students
    db.session.commit()
    
    if document.shared_with_students:
        try:
            teacher_id = int(current_user.id)
            teacher = db.session.get(Teacher, teacher_id)
            doc_name = document.title or document.original_filename
            course_name = None
            if document.course_assignment_id:
                ca = db.session.get(CourseAssignment, document.course_assignment_id)
                course_name = getattr(ca, 'course_name', None)
            message = f"Document: {doc_name}"
            if document.course_assignment_id:
                enrollments = CourseStudentAssignment.query.filter_by(course_assignment_id=document.course_assignment_id).all()
                for e in enrollments:
                    n = StudentNotification(student_id=e.student_id, course_assignment_id=document.course_assignment_id, message=message, is_read=False)
                    db.session.add(n)
            else:
                if document.session and teacher.superuser_id:
                    students = Student.query.filter_by(session=document.session, superuser_id=teacher.superuser_id, is_verified=True).all()
                    for s in students:
                        n = StudentNotification(student_id=s.id, course_assignment_id=None, message=message, is_read=False)
                        db.session.add(n)
            db.session.commit()
        except Exception:
            db.session.rollback()
            pass

    status = 'shared with students' if document.shared_with_students else 'private'
    return jsonify({
        'success': True, 
        'message': f'Document is now {status}',
        'shared': document.shared_with_students
    })

@app.route('/delete_document/<int:document_id>', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_document(document_id):
    document = Document.query.get_or_404(document_id)
    
    # Ensure the teacher owns this document
    if document.teacher_id != current_user.id:
        return jsonify({'success': False, 'message': 'Access denied'}), 403
    
    try:
        # Delete the physical file from the uploads folder
        if document.file_path and os.path.exists(document.file_path):
            os.remove(document.file_path)
        
        # Delete associated quizzes and their questions first (due to foreign key constraints)
        quizzes = Quiz.query.filter_by(document_id=document.id).all()
        for quiz in quizzes:
            # Delete quiz results first
            QuizResult.query.filter_by(quiz_id=quiz.id).delete()
            StudentQuizResult.query.filter_by(quiz_id=quiz.id).delete()
            # Delete questions
            Question.query.filter_by(quiz_id=quiz.id).delete()
            # Delete the quiz
            db.session.delete(quiz)
        
        # Delete chat history related to this document
        ChatHistory.query.filter_by(document_id=document.id).delete()
        
        # Log the deletion activity before deleting the document
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='delete_document',
            description=f'Deleted document: {document.original_filename}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        
        # Delete the document from database
        db.session.delete(document)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Document deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({
            'success': False,
            'message': f'Error deleting document: {str(e)}'
        }), 500

@app.route('/generate_quiz_from_document/<int:document_id>', methods=['POST'])
@login_required
@role_required('teacher')
def generate_quiz_from_document(document_id):
    document = Document.query.get_or_404(document_id)
    
    if document.teacher_id != current_user.id:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 403
    
    data = request.get_json() if request.is_json else request.form
    quiz_title = data.get('title', f'Quiz from {document.original_filename}')
    num_questions = int(data.get('num_questions', 5))
    
    # Generate quiz questions from document content
    questions_data = generate_questions_from_text(document.content, num_questions)
    
    # Create quiz
    quiz = Quiz(
        title=quiz_title,
        description=f'Auto-generated quiz from {document.original_filename}',
        teacher_id=current_user.id,
        document_id=document_id
    )
    
    db.session.add(quiz)
    db.session.flush()  # Get quiz ID
    
    # Add questions
    for q_data in questions_data:
        question = Question(
            quiz_id=quiz.id,
            question_text=q_data['question'],
            question_type=q_data['type'],
            option_a=q_data.get('option_a'),
            option_b=q_data.get('option_b'),
            option_c=q_data.get('option_c'),
            option_d=q_data.get('option_d'),
            correct_answer=q_data['correct_answer'],
            points=q_data.get('points', 1)
        )
        db.session.add(question)
    
    db.session.commit()
    
    # Log activity
    activity = ActivityLog(
        user_id=current_user.id,
        activity_type='generate_quiz',
        description=f'Generated quiz: {quiz_title} with {num_questions} questions',
        ip_address=request.remote_addr
    )
    db.session.add(activity)
    db.session.commit()
    
    return jsonify({
        'success': True,
        'message': 'Quiz generated successfully',
        'quiz_id': quiz.id
    })

@app.route('/api/my_students')
@login_required
@role_required('teacher')
def get_my_students():
    students = current_user.students
    return jsonify([{
        'id': s.id,
        'name': s.name,
        'roll_number': s.roll_number,
        'created_at': s.created_at.isoformat(),
        'quiz_count': len(s.quiz_results)
    } for s in students])

@app.route('/api/quiz_results/<int:quiz_id>')
@login_required
@role_required('teacher')
def get_quiz_results(quiz_id):
    quiz = Quiz.query.get_or_404(quiz_id)
    
    if quiz.teacher_id != current_user.id:
        return jsonify({'error': 'Unauthorized'}), 403
    
    results = QuizResult.query.filter_by(quiz_id=quiz_id).all()
    return jsonify([{
        'id': r.id,
        'student_name': r.student.name,
        'student_roll': r.student.roll_number,
        'score': r.score,
        'total_points': r.total_points,
        'percentage': r.percentage,
        'submitted_at': r.submitted_at.isoformat(),
        'time_taken': r.time_taken
    } for r in results])

@app.route('/api/all_quiz_results')
@login_required
@role_required('teacher')
def get_all_quiz_results():
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)

        quiz_ids = [q.id for (q,) in db.session.query(Quiz.id).filter((Quiz.teacher_id == teacher_id) | (Quiz.created_by == teacher_id)).all()]

        merged = []
        seen = set()

        if quiz_ids:
            sqr_list = db.session.query(StudentQuizResult).filter(StudentQuizResult.quiz_id.in_(quiz_ids)).all()
            for r in sqr_list:
                quiz_obj = db.session.get(Quiz, r.quiz_id)
                k = (r.id, 'student')
                seen.add(k)
                total = r.total_questions or 0
                pct = round((r.score / total) * 100, 1) if total > 0 else 0.0
                merged.append({
                    'id': r.id,
                    'student_name': getattr(r.student, 'name', 'Unknown'),
                    'quiz_title': quiz_obj.title if quiz_obj else 'Quiz',
                    'score': pct,
                    'submitted_at': r.completed_at.isoformat() if r.completed_at else None
                })

            legacy_list = db.session.query(QuizResult).filter(QuizResult.quiz_id.in_(quiz_ids)).all()
            for r in legacy_list:
                k = (r.id, 'legacy')
                if k in seen:
                    continue
                total = r.total_questions or 0
                pct = round((r.score / total) * 100, 1) if total > 0 else 0.0
                merged.append({
                    'id': r.id,
                    'student_name': getattr(getattr(r, 'student', None), 'name', 'Unknown'),
                    'quiz_title': getattr(r.quiz, 'title', 'Quiz'),
                    'score': pct,
                    'submitted_at': r.completed_at.isoformat() if r.completed_at else None
                })

        merged.sort(key=lambda x: x.get('submitted_at') or '', reverse=True)
        return jsonify(merged)
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/submitted_quizzes')
@login_required
@role_required('teacher')
def get_submitted_quizzes():
    try:
        teacher_id = int(current_user.id[8:]) if isinstance(current_user.id, str) and current_user.id.startswith('teacher_') else int(current_user.id)
        session_filter = request.args.get('session')

        quiz_ids = [q.id for q in db.session.query(Quiz.id).filter((Quiz.teacher_id == teacher_id) | (Quiz.created_by == teacher_id)).all()]
        try:
            teacher_course_ids = [cid for (cid,) in db.session.query(CourseAssignment.id).filter(CourseAssignment.teacher_id == teacher_id).all()]
            if teacher_course_ids:
                extra_quiz_ids = [q.id for q in db.session.query(Quiz.id).filter(Quiz.course_assignment_id.in_(teacher_course_ids)).all()]
                quiz_ids = list({*quiz_ids, *extra_quiz_ids})
        except Exception:
            pass

        results = []

        if quiz_ids:
            sqr_q = db.session.query(StudentQuizResult).filter(StudentQuizResult.quiz_id.in_(quiz_ids))
            if session_filter:
                sqr_q = sqr_q.join(Student, StudentQuizResult.student_id == Student.id).filter(Student.session == session_filter)
            sqr_list = sqr_q.all()
            seen = set()
            for r in sqr_list:
                quiz_obj = db.session.get(Quiz, r.quiz_id)
                k = (r.quiz_id, r.student_id)
                seen.add(k)
                results.append({
                    'id': r.id,
                    'student_name': getattr(r.student, 'name', 'Unknown'),
                    'session': getattr(r.student, 'session', None),
                    'quiz_title': quiz_obj.title if quiz_obj else 'Quiz',
                    'course_name': (getattr(quiz_obj, 'course_name', None) or getattr(getattr(quiz_obj, 'course_assignment', None), 'course_name', None)) if quiz_obj else None,
                    'obtained_marks': r.score,
                    'total_marks': r.total_questions,
                    'submitted_at': r.completed_at.isoformat() if r.completed_at else None
                })

            qr_q = db.session.query(QuizResult).filter(QuizResult.quiz_id.in_(quiz_ids))
            qr_list = qr_q.all()
            for r in qr_list:
                quiz_obj = db.session.get(Quiz, r.quiz_id)
                student_obj = None
                try:
                    student_obj = db.session.get(Student, r.student_id)
                except Exception:
                    student_obj = None
                student_name = getattr(student_obj, 'name', 'Unknown')
                student_session = getattr(student_obj, 'session', None)
                k = (r.quiz_id, getattr(student_obj, 'id', None))
                if k in seen:
                    continue
                results.append({
                    'id': r.id,
                    'student_name': student_name,
                    'session': student_session or getattr(quiz_obj, 'session', None),
                    'quiz_title': quiz_obj.title if quiz_obj else 'Quiz',
                    'course_name': (getattr(quiz_obj, 'course_name', None) or getattr(getattr(quiz_obj, 'course_assignment', None), 'course_name', None)) if quiz_obj else None,
                    'obtained_marks': r.score,
                    'total_marks': r.total_questions,
                    'submitted_at': r.completed_at.isoformat() if r.completed_at else None
                })

        results.sort(key=lambda x: x.get('submitted_at') or '', reverse=True)
        return jsonify({'success': True, 'results': results})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/events/teacher/quiz_submissions')
@login_required
@role_required('teacher')
def events_teacher_quiz_submissions():
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
    except:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 403
    if teacher_id not in _teacher_quiz_event_queues:
        _teacher_quiz_event_queues[teacher_id] = queue.Queue()
    q = _teacher_quiz_event_queues[teacher_id]
    def _stream():
        yield 'event: ping\ndata: {}\n\n'
        while True:
            try:
                msg = q.get(timeout=15)
                yield f'data: {msg}\n\n'
            except:
                yield 'event: ping\ndata: {}\n\n'
    return Response(_stream(), mimetype='text/event-stream')

@app.route('/api/teacher/quiz_result/<int:result_id>/ai_feedback')
@login_required
@role_required('teacher')
def quiz_result_ai_feedback(result_id):
    try:
        stored = AIQuizFeedback.query.filter_by(result_id=result_id).first()
        if stored:
            html = stored.feedback_html or ''
            try:
                import re
                html = re.sub(r'<h[1-6][^>]*>\s*(?:<i[^>]*>.*?</i>\s*)?AI Feedback\s*</h[1-6]>', '', html, flags=re.IGNORECASE|re.DOTALL)
                html = re.sub(r"<div[^>]*margin-bottom:12px[^>]*>.*?</div>", "", html, flags=re.IGNORECASE|re.DOTALL)
                html = re.sub(r"Here(?:\s+is|'?s)\s+your\s+feedback[^<]*", "", html, flags=re.IGNORECASE)
            except Exception:
                pass
            return jsonify({'success': True, 'html': html})
        return jsonify({'success': False, 'message': 'Feedback not available'}), 404
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/quiz_result/<int:result_id>/view')
@login_required
@role_required('teacher')
def view_quiz_result(result_id):
    try:
        # Support both StudentQuizResult and legacy QuizResult
        result = db.session.get(StudentQuizResult, result_id)
        if not result:
            result = db.session.get(QuizResult, result_id)
        if not result:
            return jsonify({'success': False, 'message': 'Result not found'}), 404
        quiz = db.session.get(Quiz, result.quiz_id)
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        # Authorize: quiz must belong to this teacher
        if getattr(quiz, 'teacher_id', None) != teacher_id and getattr(quiz, 'created_by', None) != teacher_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403

        # Prepare question set and student answers
        answers = json.loads(result.answers or '{}')
        def _norm(v):
            s = str(v).strip().upper() if v is not None else None
            if not s:
                return None
            if s in ('A', 'B', 'C', 'D'):
                return s
            m = re.search(r"\b([A-D])\b", s)
            return m.group(1) if m else None
        if hasattr(quiz, 'questions') and quiz.questions:
            questions = quiz.questions
            items = []
            for q in questions:
                q_id = str(q.id)
                q_text = q.question_text
                correct = q.correct_answer
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                explanation = ''
                if awarded:
                    is_correct = bool(awarded == (q.points or 1))
                if q.question_type == 'mcq' and ua and ca and ua == ca:
                    is_correct = True
                    awarded = awarded or (q.points or 1)
                elif q.question_type == 'mcq':
                    if ca:
                        if not ua:
                            explanation = f"No option selected. Expected: {ca}."
                        elif ua != ca:
                            explanation = f"Incorrect. Expected option {ca}; your answer: {ua}."
                    else:
                        explanation = f"Correct answer not provided; evaluated fairly. Awarded: {awarded}/{q.points or 1}"
                elif q.question_type == 'theoretical':
                    ct = str(correct or '')
                    if ct and ct.upper() not in ('A','B','C','D'):
                        nt = _normalize_ans_text(student_ans)
                        ct_norm = _normalize_ans_text(ct)
                        aw, ratio, coverage = _compute_theoretical_award(nt, ct_norm, (q.points or 1))
                        if awarded:
                            pass
                        elif aw == (q.points or 1):
                            is_correct = True
                        elif aw > 0:
                            explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                        else:
                            explanation = f"Expected: {correct}; Your answer: {student_ans}"
                        awarded = awarded or aw
                    else:
                        nt = re.sub(r'[^a-z0-9 ]+', ' ', str(student_ans or '').strip().lower())
                        nt = re.sub(r'\s+', ' ', nt).strip()
                        qt_norm = re.sub(r'[^a-z0-9 ]+', ' ', str(q_text or '').strip().lower())
                        qt_norm = re.sub(r'\s+', ' ', qt_norm).strip()
                        ratio = SequenceMatcher(None, nt, qt_norm).ratio()
                        sig = re.findall(r'\b[a-z0-9]{4,}\b', qt_norm)
                        uniq = list(dict.fromkeys(sig))
                        matches = sum(1 for w in uniq if w in nt)
                        coverage = (matches / len(uniq)) if uniq else 0
                        if ratio >= 0.6 and coverage >= 0.5:
                            awarded = awarded or max(1, int(round((q.points or 1) * 0.5)))
                            explanation = f"Partial credit via keywords ({int(round(coverage*100))}% match)."
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.points or 1,
                    'awarded': awarded,
                    'is_correct': bool(is_correct),
                    'explanation': explanation
                })
        else:
            q_list = parse_quiz_content(quiz.content)
            items = []
            for q in q_list:
                q_id = str(q.get('id', ''))
                q_text = q.get('question_text') or q.get('text')
                correct = q.get('correct_answer')
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                explanation = ''
                if awarded:
                    is_correct = bool(awarded == (q.get('points', 1)))
                if q.get('options'):
                    if ua and ca and ua == ca:
                        is_correct = True
                        awarded = awarded or q.get('points', 1)
                    else:
                        if ca:
                            if not ua:
                                explanation = f"No option selected. Expected: {ca}."
                            elif ua and ua != ca:
                                explanation = f"Incorrect. Expected option {ca}; your answer: {ua}."
                        else:
                            explanation = f"Correct answer not provided; evaluated fairly. Awarded: {awarded}/{q.get('points', 1)}"
                else:
                    ct = str(correct or '')
                    nt = re.sub(r'[^a-z0-9 ]+', ' ', str(student_ans or '').strip().lower())
                    nt = re.sub(r'\s+', ' ', nt).strip()
                    if ct:
                        ct_norm = re.sub(r'[^a-z0-9 ]+', ' ', ct.strip().lower())
                        ct_norm = re.sub(r'\s+', ' ', ct_norm).strip()
                        ratio = SequenceMatcher(None, nt, ct_norm).ratio()
                        sig = re.findall(r'\b[a-z0-9]{4,}\b', ct_norm)
                        uniq = list(dict.fromkeys(sig))
                        matches = sum(1 for w in uniq if w in nt)
                        coverage = (matches / len(uniq)) if uniq else 0
                        if ct_norm == nt or ratio >= 0.9:
                            is_correct = True
                            awarded = awarded or q.get('points', 1)
                        elif ratio >= 0.7 and coverage >= 0.6:
                            awarded = awarded or max(1, int(round((q.get('points', 1)) * 0.5)))
                            explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                        else:
                            explanation = f"Expected: {correct}; Your answer: {student_ans}"
                    else:
                        qt_norm = re.sub(r'[^a-z0-9 ]+', ' ', str(q_text or '').strip().lower())
                        qt_norm = re.sub(r'\s+', ' ', qt_norm).strip()
                        ratio = SequenceMatcher(None, nt, qt_norm).ratio()
                        sig = re.findall(r'\b[a-z0-9]{4,}\b', qt_norm)
                        uniq = list(dict.fromkeys(sig))
                        matches = sum(1 for w in uniq if w in nt)
                        coverage = (matches / len(uniq)) if uniq else 0
                        if ratio >= 0.6 and coverage >= 0.5:
                            awarded = awarded or max(1, int(round((q.get('points', 1)) * 0.5)))
                            explanation = f"Partial credit via keywords ({int(round(coverage*100))}% match)."
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.get('points', 1),
                    'awarded': awarded,
                    'is_correct': is_correct,
                    'explanation': explanation
                })

        student_name = None
        student_session = None
        if isinstance(result, StudentQuizResult):
            student_name = getattr(result.student, 'name', None)
            student_session = getattr(result.student, 'session', None)
        else:
            student_name = getattr(getattr(result, 'student', None), 'name', None)

        total_points = result.total_questions
        obtained = result.score

        return render_template(
            'quiz_result_view.html',
            quiz_title=quiz.title,
            student_name=student_name,
            student_session=student_session,
            obtained=obtained,
            total=total_points,
            submitted_at=result.completed_at.strftime('%Y-%m-%d %H:%M:%S') if result.completed_at else '',
            items=items
        )

        # Render lightweight HTML view without creating a template file
        from flask import render_template_string
        html = render_template_string(
            """
            <!doctype html>
            <html lang="en">
            <head>
              <meta charset="utf-8">
              <meta name="viewport" content="width=device-width, initial-scale=1">
              <title>Autograded Quiz Result</title>
              <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
              <style>
                .correct { color: #198754; }
                .incorrect { color: #dc3545; }
                .q-card { border: 1px solid #e9ecef; border-radius: .5rem; padding: .75rem; margin-bottom: .75rem; }
                .small-muted { font-size: .9rem; color: #6c757d; }
              </style>
            </head>
            <body class="bg-light">
              <div class="container py-4">
                <div class="d-flex justify-content-between align-items-center mb-3">
                  <h4 class="mb-0">{{ quiz_title }}</h4>
                  <button class="btn btn-outline-secondary" onclick="window.print()"><i class="bi bi-printer"></i> Print</button>
                </div>
                <div class="card mb-3">
                  <div class="card-body">
                    <div class="row">
                      <div class="col-md-6">
                        <div><strong>Student:</strong> {{ student_name or 'Unknown' }}</div>
                        {% if student_session %}<div class="small-muted">Session: {{ student_session }}</div>{% endif %}
                      </div>
                      <div class="col-md-6 text-md-end">
                        <div><strong>Score:</strong> {{ obtained }} / {{ total }}</div>
                        <div class="small-muted">Submitted: {{ submitted_at }}</div>
                      </div>
                    </div>
                  </div>
                </div>

                <div class="mb-2"><strong>Auto-graded Details</strong></div>
                {% for item in items %}
                  <div class="q-card">
                    <div class="mb-1"><strong>Q{{ loop.index }}.</strong> {{ item.text }}</div>
                    <div class="small-muted">Marks: {{ item.points }}</div>
                    <div class="mt-2">
                      <div>Student Answer: <span class="{{ 'correct' if item.is_correct else 'incorrect' }}">{{ item.student or 'N/A' }}</span></div>
                      <div>Correct Answer: <span class="text-dark">{{ item.correct or 'N/A' }}</span></div>
                    </div>
                  </div>
                {% endfor %}
              </div>
            </body>
            </html>
            """,
            quiz_title=quiz.title,
            student_name=student_name,
            student_session=student_session,
            obtained=obtained,
            total=total_points,
            submitted_at=result.completed_at.strftime('%Y-%m-%d %H:%M:%S') if result.completed_at else '',
            items=items
        )
        return html
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/quiz_result/<int:result_id>/pdf')
@login_required
@role_required('teacher')
def teacher_view_quiz_result_pdf(result_id):
    try:
        result = db.session.get(StudentQuizResult, result_id)
        if not result:
            result = db.session.get(QuizResult, result_id)
        if not result:
            return jsonify({'success': False, 'message': 'Result not found'}), 404
        quiz = db.session.get(Quiz, result.quiz_id)
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        if getattr(quiz, 'teacher_id', None) != teacher_id and getattr(quiz, 'created_by', None) != teacher_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403
        answers = json.loads(result.answers or '{}')
        def _norm(v):
            s = str(v).strip().upper() if v is not None else None
            if not s:
                return None
            if s in ('A', 'B', 'C', 'D'):
                return s
            m = re.search(r"\b([A-D])\b", s)
            return m.group(1) if m else None
        if hasattr(quiz, 'questions') and quiz.questions:
            items = []
            for q in quiz.questions:
                q_id = str(q.id)
                q_text = q.question_text
                correct = q.correct_answer
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = 0
                explanation = ''
                if q.question_type == 'mcq' and ua and ca and ua == ca:
                    is_correct = True
                    awarded = q.points or 1
                elif q.question_type == 'theoretical':
                    ct = str(correct or '')
                    if ct and ct.upper() not in ('A','B','C','D'):
                        nt = _normalize_ans_text(student_ans)
                        ct_norm = _normalize_ans_text(ct)
                        aw, ratio, coverage = _compute_theoretical_award(nt, ct_norm, (q.points or 1))
                        awarded = aw
                        is_correct = bool(aw == (q.points or 1))
                        if not is_correct and student_ans and correct:
                            explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.points or 1,
                    'awarded': awarded,
                    'is_correct': bool(is_correct),
                    'explanation': explanation
                })
        else:
            q_list = parse_quiz_content(quiz.content)
            items = []
            for q in q_list:
                q_id = str(q.get('id', ''))
                q_text = q.get('question_text') or q.get('text')
                correct = q.get('correct_answer')
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = 0
                explanation = ''
                if q.get('options'):
                    if ua and ca and ua == ca:
                        is_correct = True
                        awarded = q.get('points', 1)
                else:
                    ct = str(correct or '')
                    nt = re.sub(r'[^a-z0-9 ]+', ' ', str(student_ans or '').strip().lower())
                    nt = re.sub(r'\s+', ' ', nt).strip()
                    if ct:
                        ct_norm = re.sub(r'[^a-z0-9 ]+', ' ', ct.strip().lower())
                        ct_norm = re.sub(r'\s+', ' ', ct_norm).strip()
                        ratio = SequenceMatcher(None, nt, ct_norm).ratio()
                        sig = re.findall(r'\b[a-z0-9]{4,}\b', ct_norm)
                        uniq = list(dict.fromkeys(sig))
                        matches = sum(1 for w in uniq if w in nt)
                        coverage = (matches / len(uniq)) if uniq else 0
                        if ct_norm == nt or ratio >= 0.9:
                            is_correct = True
                            awarded = q.get('points', 1)
                        elif ratio >= 0.7 and coverage >= 0.6:
                            awarded = max(1, int(round((q.get('points', 1)) * 0.5)))
                            explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                        else:
                            explanation = f"Expected: {correct}; Your answer: {student_ans}"
                    else:
                        qt_norm = re.sub(r'[^a-z0-9 ]+', ' ', str(q_text or '').strip().lower())
                        qt_norm = re.sub(r'\s+', ' ', qt_norm).strip()
                        ratio = SequenceMatcher(None, nt, qt_norm).ratio()
                        sig = re.findall(r'\b[a-z0-9]{4,}\b', qt_norm)
                        uniq = list(dict.fromkeys(sig))
                        matches = sum(1 for w in uniq if w in nt)
                        coverage = (matches / len(uniq)) if uniq else 0
                        if ratio >= 0.6 and coverage >= 0.5:
                            awarded = max(1, int(round((q.get('points', 1)) * 0.5)))
                            explanation = f"Partial credit via keywords ({int(round(coverage*100))}% match)."
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.get('points', 1),
                    'awarded': awarded,
                    'is_correct': is_correct,
                    'explanation': explanation
                })
        student_name = None
        student_session = None
        if isinstance(result, StudentQuizResult):
            student_name = getattr(result.student, 'name', None)
            student_session = getattr(result.student, 'session', None)
        else:
            student_name = getattr(getattr(result, 'student', None), 'name', None)
        total_points = result.total_questions
        obtained = result.score
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=50, bottomMargin=50, leftMargin=50, rightMargin=50)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle('TitleStyle', parent=styles['Title'], alignment=TA_CENTER, textColor=colors.black, fontSize=18)
        subtitle_style = ParagraphStyle('SubTitleStyle', parent=styles['Heading2'], alignment=TA_CENTER, textColor=colors.gray, fontSize=12)
        normal = styles['Normal']
        story = []
        story.append(Paragraph("Autograded Quiz Result", title_style))
        story.append(Paragraph(quiz.title, subtitle_style))
        story.append(Spacer(1, 12))
        header_data = [
            ["Student", student_name or "Unknown", "Score", f"{obtained} / {total_points}"],
            ["Session", student_session or "-", "Submitted", result.completed_at.strftime('%Y-%m-%d %H:%M:%S') if result.completed_at else "-"],
        ]
        header_table = Table(header_data, colWidths=[70, 200, 70, 160])
        header_table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.whitesmoke),
            ('TEXTCOLOR', (0,0), (-1,-1), colors.black),
            ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
            ('ALIGN', (0,0), (-1,-1), 'LEFT'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
            ('FONTSIZE', (0,0), (-1,-1), 10),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
        ]))
        story.append(header_table)
        story.append(Spacer(1, 14))
        for idx, item in enumerate(items, start=1):
            story.append(Paragraph(f"<b>Q{idx}.</b> {item['text']}", normal))
            story.append(Spacer(1, 4))
            marks_text = f"Marks: {'%02d' % item['awarded'] if item['awarded'] != 0 else '0'}"
            story.append(Paragraph(marks_text, ParagraphStyle('Meta', parent=normal, textColor=colors.gray, fontSize=9)))
            student_ans_text = item['student'] or 'N/A'
            correct_ans_text = item['correct'] or 'N/A'
            story.append(Paragraph(f"Student Answer: <font color='{ 'green' if item['is_correct'] else 'red' }'>{student_ans_text}</font>", normal))
            story.append(Paragraph(f"Correct Answer: <font color='black'>{correct_ans_text}</font>", normal))
            if item.get('explanation'):
                story.append(Paragraph(f"<font color='gray'>Feedback: {item['explanation']}</font>", normal))
            story.append(Spacer(1, 10))
        doc.build(story)
        buffer.seek(0)
        filename = f"{quiz.title.replace(' ', '_')}_result.pdf"
        return send_file(buffer, as_attachment=False, download_name=filename, mimetype='application/pdf')
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500
@app.route('/api/teacher/quiz_result/<int:result_id>/delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_quiz_result(result_id):
    try:
        result = db.session.get(StudentQuizResult, result_id)
        legacy = False
        if not result:
            result = db.session.get(QuizResult, result_id)
            legacy = True
        if not result:
            return jsonify({'success': False, 'message': 'Result not found'}), 404
        quiz = db.session.get(Quiz, result.quiz_id)
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        if getattr(quiz, 'teacher_id', None) != teacher_id and getattr(quiz, 'created_by', None) != teacher_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403
        if not legacy:
            fb = AIQuizFeedback.query.filter_by(result_id=result_id).first()
            if fb:
                db.session.delete(fb)
        db.session.delete(result)
        db.session.commit()
        return jsonify({'success': True, 'message': 'Submission deleted'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/quiz_result/<int:result_id>/view')
@login_required
@role_required('student')
def student_view_quiz_result(result_id):
    try:
        result = db.session.get(StudentQuizResult, result_id)
        if not result:
            result = db.session.get(QuizResult, result_id)
        if not result:
            return jsonify({'success': False, 'message': 'Result not found'}), 404
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        if getattr(result, 'student_id', None) != student_id and getattr(getattr(result, 'student', None), 'id', None) != student_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403
        quiz = db.session.get(Quiz, result.quiz_id)
        answers = json.loads(result.answers or '{}')
        def _norm(v):
            s = str(v).strip().upper() if v is not None else None
            if not s:
                return None
            if s in ('A', 'B', 'C', 'D'):
                return s
            m = re.search(r"\b([A-D])\b", s)
            return m.group(1) if m else None
        if hasattr(quiz, 'questions') and quiz.questions:
            items = []
            for q in quiz.questions:
                q_id = str(q.id)
                q_text = q.question_text
                correct = q.correct_answer
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                explanation = ''
                if awarded:
                    is_correct = bool(awarded == (q.points or 1))
                if q.question_type == 'mcq' and ua and ca and ua == ca:
                    is_correct = True
                    awarded = awarded or (q.points or 1)
                elif q.question_type == 'mcq':
                    if ca:
                        if not ua:
                            explanation = f"No option selected. Expected: {ca}."
                        elif ua != ca:
                            explanation = f"Incorrect. Expected option {ca}; your answer: {ua}."
                    else:
                        explanation = f"Correct answer not provided; evaluated fairly. Awarded: {awarded}/{q.points or 1}"
                elif q.question_type == 'theoretical':
                    ct = str(correct or '')
                    if ct and ct.upper() not in ('A','B','C','D'):
                        nt = _normalize_ans_text(student_ans)
                        ct_norm = _normalize_ans_text(ct)
                        aw, ratio, coverage = _compute_theoretical_award(nt, ct_norm, (q.points or 1))
                        if awarded:
                            pass
                        elif aw == (q.points or 1):
                            is_correct = True
                        elif aw > 0 and not awarded:
                            explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                        elif not awarded:
                            explanation = f"Expected: {correct}; Your answer: {student_ans}"
                        awarded = awarded or aw
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.points or 1,
                    'awarded': awarded,
                    'is_correct': bool(is_correct),
                    'explanation': explanation
                })
        else:
            q_list = parse_quiz_content(quiz.content)
            items = []
            for q in q_list:
                q_id = str(q.get('id', ''))
                q_text = q.get('question_text') or q.get('text')
                correct = q.get('correct_answer')
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                explanation = ''
                if awarded:
                    is_correct = bool(awarded == (q.get('points', 1)))
                if q.get('options'):
                    if ua and ca and ua == ca:
                        is_correct = True
                        awarded = awarded or q.get('points', 1)
                    else:
                        if ca:
                            if not ua:
                                explanation = f"No option selected. Expected: {ca}."
                            elif ua and ua != ca:
                                explanation = f"Incorrect. Expected option {ca}; your answer: {ua}."
                        else:
                            explanation = f"Correct answer not provided; evaluated fairly. Awarded: {awarded}/{q.get('points', 1)}"
                else:
                    ct = str(correct or '')
                    nt = re.sub(r'[^a-z0-9 ]+', ' ', str(student_ans or '').strip().lower())
                    nt = re.sub(r'\s+', ' ', nt).strip()
                    ct_norm = re.sub(r'[^a-z0-9 ]+', ' ', ct.strip().lower())
                    ct_norm = re.sub(r'\s+', ' ', ct_norm).strip()
                    ratio = SequenceMatcher(None, nt, ct_norm).ratio()
                    sig = re.findall(r'\b[a-z0-9]{4,}\b', ct_norm)
                    uniq = list(dict.fromkeys(sig))
                    matches = sum(1 for w in uniq if w in nt)
                    coverage = (matches / len(uniq)) if uniq else 0
                    if ct and nt and (ct_norm == nt or ratio >= 0.9):
                        is_correct = True
                        awarded = awarded or q.get('points', 1)
                    elif ratio >= 0.7 and coverage >= 0.6:
                        awarded = awarded or max(1, int(round((q.get('points', 1)) * 0.5)))
                        explanation = f"Partial credit ({int(round(coverage*100))}% key points). Expected: {correct}; Your answer: {student_ans}"
                    else:
                        explanation = f"Expected: {correct}; Your answer: {student_ans}"
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.get('points', 1),
                    'awarded': awarded,
                    'is_correct': is_correct,
                    'explanation': explanation
                })
        student_name = None
        student_session = None
        if isinstance(result, StudentQuizResult):
            student_name = getattr(result.student, 'name', None)
            student_session = getattr(result.student, 'session', None)
        else:
            student_name = getattr(getattr(result, 'student', None), 'name', None)
        total_points = result.total_questions
        obtained = result.score
        return render_template(
            'quiz_result_view.html',
            quiz_title=quiz.title,
            student_name=student_name,
            student_session=student_session,
            obtained=obtained,
            total=total_points,
            submitted_at=result.completed_at.strftime('%Y-%m-%d %H:%M:%S') if result.completed_at else '',
            items=items
        )
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/quiz_result/<int:result_id>/pdf')
@login_required
@role_required('student')
def student_view_quiz_result_pdf(result_id):
    try:
        result = db.session.get(StudentQuizResult, result_id)
        if not result:
            result = db.session.get(QuizResult, result_id)
        if not result:
            return jsonify({'success': False, 'message': 'Result not found'}), 404
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        if getattr(result, 'student_id', None) != student_id and getattr(getattr(result, 'student', None), 'id', None) != student_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403
        quiz = db.session.get(Quiz, result.quiz_id)
        answers = json.loads(result.answers or '{}')
        def _norm(v):
            s = str(v).strip().upper() if v is not None else None
            if not s:
                return None
            if s in ('A', 'B', 'C', 'D'):
                return s
            m = re.search(r"\b([A-D])\b", s)
            return m.group(1) if m else None
        if hasattr(quiz, 'questions') and quiz.questions:
            items = []
            for q in quiz.questions:
                q_id = str(q.id)
                q_text = q.question_text
                correct = q.correct_answer
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                if q.question_type == 'mcq' and ua and ca and ua == ca:
                    is_correct = True
                    awarded = awarded or (q.points or 1)
                elif q.question_type == 'theoretical':
                    ct = str(correct or '')
                    if ct and ct.upper() not in ('A','B','C','D'):
                        nt = _normalize_ans_text(student_ans)
                        ct_norm = _normalize_ans_text(ct)
                        aw, ratio, coverage = _compute_theoretical_award(nt, ct_norm, (q.points or 1))
                        if awarded:
                            pass
                        elif aw == (q.points or 1):
                            is_correct = True
                        awarded = awarded or aw
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.points or 1,
                    'awarded': awarded,
                    'is_correct': bool(is_correct)
                })
        else:
            q_list = parse_quiz_content(quiz.content)
            items = []
            for q in q_list:
                q_id = str(q.get('id', ''))
                q_text = q.get('question_text') or q.get('text')
                correct = q.get('correct_answer')
                student_ans = answers.get(q_id, '')
                ua = _norm(student_ans)
                ca = _norm(correct)
                is_correct = False
                awarded = answers.get(f"__awarded__{q_id}", 0)
                try:
                    awarded = int(awarded)
                except Exception:
                    awarded = 0
                if q.get('options'):
                    if ua and ca and ua == ca:
                        is_correct = True
                        awarded = awarded or q.get('points', 1)
                else:
                    ct = str(correct or '')
                    nt = re.sub(r'[^a-z0-9 ]+', ' ', str(student_ans or '').strip().lower())
                    nt = re.sub(r'\s+', ' ', nt).strip()
                    ct_norm = re.sub(r'[^a-z0-9 ]+', ' ', ct.strip().lower())
                    ct_norm = re.sub(r'\s+', ' ', ct_norm).strip()
                    ratio = SequenceMatcher(None, nt, ct_norm).ratio()
                    sig = re.findall(r'\b[a-z0-9]{4,}\b', ct_norm)
                    uniq = list(dict.fromkeys(sig))
                    matches = sum(1 for w in uniq if w in nt)
                    coverage = (matches / len(uniq)) if uniq else 0
                    if ct and nt and (ct_norm == nt or ratio >= 0.9):
                        is_correct = True
                        awarded = awarded or q.get('points', 1)
                    elif ratio >= 0.7 and coverage >= 0.6:
                        awarded = awarded or max(1, int(round((q.get('points', 1)) * 0.5)))
                items.append({
                    'text': q_text,
                    'correct': correct,
                    'student': student_ans,
                    'points': q.get('points', 1),
                    'awarded': awarded,
                    'is_correct': is_correct
                })
        student_name = None
        student_session = None
        if isinstance(result, StudentQuizResult):
            student_name = getattr(result.student, 'name', None)
            student_session = getattr(result.student, 'session', None)
        else:
            student_name = getattr(getattr(result, 'student', None), 'name', None)
        total_points = result.total_questions
        obtained = result.score
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=50, bottomMargin=50, leftMargin=50, rightMargin=50)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle('TitleStyle', parent=styles['Title'], alignment=TA_CENTER, textColor=colors.black, fontSize=18)
        subtitle_style = ParagraphStyle('SubTitleStyle', parent=styles['Heading2'], alignment=TA_CENTER, textColor=colors.gray, fontSize=12)
        normal = styles['Normal']
        story = []
        story.append(Paragraph(f"Autograded Quiz Result", title_style))
        story.append(Paragraph(f"{quiz.title}", subtitle_style))
        story.append(Spacer(1, 12))
        header_data = [
            ["Student", student_name or "Unknown", "Score", f"{obtained} / {total_points}"],
            ["Session", student_session or "-", "Submitted", result.completed_at.strftime('%Y-%m-%d %H:%M:%S') if result.completed_at else "-"],
        ]
        header_table = Table(header_data, colWidths=[70, 200, 70, 160])
        header_table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.whitesmoke),
            ('TEXTCOLOR', (0,0), (-1,-1), colors.black),
            ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
            ('ALIGN', (0,0), (-1,-1), 'LEFT'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
            ('FONTSIZE', (0,0), (-1,-1), 10),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
        ]))
        story.append(header_table)
        story.append(Spacer(1, 14))
        for idx, item in enumerate(items, start=1):
            story.append(Paragraph(f"<b>Q{idx}.</b> {item['text']}", normal))
            story.append(Spacer(1, 4))
            marks_text = f"Marks: {'%02d' % item['awarded'] if item['awarded'] != 0 else '0'}"
            story.append(Paragraph(marks_text, ParagraphStyle('Meta', parent=normal, textColor=colors.gray, fontSize=9)))
            student_color = colors.green if item['is_correct'] else colors.red
            student_ans_text = item['student'] or 'N/A'
            correct_ans_text = item['correct'] or 'N/A'
            story.append(Paragraph(f"Student Answer: <font color='{ 'green' if item['is_correct'] else 'red' }'>{student_ans_text}</font>", normal))
            story.append(Paragraph(f"Correct Answer: <font color='black'>{correct_ans_text}</font>", normal))
            if item.get('explanation'):
                story.append(Paragraph(f"<font color='gray'>Feedback: {item['explanation']}</font>", normal))
            story.append(Spacer(1, 10))
        doc.build(story)
        buffer.seek(0)
        filename = f"{quiz.title.replace(' ', '_')}_result.pdf"
        return send_file(buffer, as_attachment=False, download_name=filename, mimetype='application/pdf')
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500
@app.route('/get_teacher_assigned_courses')
@login_required
@role_required('teacher')
def get_teacher_assigned_courses():
    """Get courses assigned to the current teacher"""
    try:
        # Get current teacher ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
        else:
            teacher_id = int(current_user.id)  # Direct integer ID
        
        courses = db.session.query(
            CourseAssignment,
            db.func.count(CourseStudentAssignment.student_id).label('student_count')
        ).outerjoin(
            CourseStudentAssignment, CourseAssignment.id == CourseStudentAssignment.course_assignment_id
        ).filter(
            CourseAssignment.teacher_id == teacher_id
        ).group_by(CourseAssignment.id).all()
        
        courses_data = [{
            'id': course.CourseAssignment.id,
            'course_name': course.CourseAssignment.course_name,
            'session': course.CourseAssignment.session,
            'student_count': course.student_count,
            'created_at': course.CourseAssignment.created_at.isoformat()
        } for course in courses]
        
        return jsonify({
            'success': True,
            'courses': courses_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_courses_by_session/<session>')
@login_required
@role_required('teacher')
def get_courses_by_session(session):
    """Get courses assigned to the current teacher for a specific session"""
    try:
        # Get current teacher ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
        else:
            teacher_id = int(current_user.id)  # Direct integer ID
        
        courses = db.session.query(CourseAssignment).filter(
            CourseAssignment.teacher_id == teacher_id,
            CourseAssignment.session == session
        ).all()
        
        courses_data = [{
            'id': course.id,
            'course_name': course.course_name,
            'session': course.session,
            'created_at': course.created_at.isoformat()
        } for course in courses]
        
        return jsonify({
            'success': True,
            'courses': courses_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/get_course_students/<int:course_id>')
@login_required
@role_required('teacher')
def get_course_students(course_id):
    """Get students assigned to a specific course"""
    try:
        # Get current teacher ID - handle both string and integer IDs
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])  # Remove 'teacher_' prefix
        else:
            teacher_id = int(current_user.id)  # Direct integer ID
        
        # Verify the course belongs to the current teacher
        course = CourseAssignment.query.filter_by(
            id=course_id,
            teacher_id=teacher_id
        ).first()
        
        if not course:
            return jsonify({'success': False, 'message': 'Course not found'}), 404
        
        # Get students assigned to this course
        students = db.session.query(Student).join(
            CourseStudentAssignment, Student.id == CourseStudentAssignment.student_id
        ).filter(
            CourseStudentAssignment.course_assignment_id == course_id
        ).all()
        
        students_data = [{
            'id': student.id,
            'name': student.name,
            'roll_no': student.roll_no,
            'student_id': student.student_id,
            'session': student.session,
            'profile_picture': student.profile_picture
        } for student in students]
        
        return jsonify({
            'success': True,
            'course': {
                'id': course.id,
                'course_name': course.course_name,
                'session': course.session
            },
            'students': students_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

# Assignment routes
@app.route('/api/teacher/sessions')
@login_required
@role_required('teacher')
def get_teacher_sessions():
    """Get unique sessions for the current teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        print(f"get_teacher_sessions called for teacher_id: {teacher_id}")
        
        # Get unique sessions from course assignments
        sessions = db.session.query(CourseAssignment.session).filter(
            CourseAssignment.teacher_id == teacher_id
        ).distinct().all()
        
        print(f"Raw sessions query result: {sessions}")
        
        sessions_list = [session[0] for session in sessions if session[0]]
        
        print(f"Processed sessions_list: {sessions_list}")
        
        return jsonify({
            'success': True,
            'sessions': sessions_list
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/courses/<session>')
@login_required
@role_required('teacher')
def get_teacher_courses_by_session(session):
    """Get courses for the current teacher in a specific session"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        courses = db.session.query(CourseAssignment).filter(
            CourseAssignment.teacher_id == teacher_id,
            CourseAssignment.session == session
        ).all()
        
        courses_data = [{
            'id': course.id,
            'course_name': course.course_name,
            'session': course.session
        } for course in courses]
        
        return jsonify({
            'success': True,
            'courses': courses_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/documents/<int:course_assignment_id>')
@login_required
@role_required('teacher')
def get_course_documents(course_assignment_id):
    """Get documents for a specific course assignment"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Verify the course belongs to the current teacher
        course = CourseAssignment.query.filter_by(
            id=course_assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not course:
            return jsonify({'success': False, 'message': 'Course not found'}), 404
        
        # Get documents for this course
        documents = Document.query.filter_by(
            course_assignment_id=course_assignment_id,
            teacher_id=teacher_id
        ).all()
        
        documents_data = [{
            'id': doc.id,
            'title': doc.title or doc.original_filename,
            'filename': doc.original_filename,
            'uploaded_at': doc.uploaded_at.isoformat()
        } for doc in documents]
        
        return jsonify({
            'success': True,
            'documents': documents_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/generate_assignment', methods=['POST'])
@login_required
@role_required('teacher')
def generate_assignment():
    """Generate assignment using ChatGPT API"""
    try:
        data = request.get_json()
        
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Validate required fields
        required_fields = ['title', 'course_assignment_id', 'document_ids', 'marks', 'due_date', 'question_count']
        for field in required_fields:
            if field not in data:
                return jsonify({'success': False, 'message': f'Missing required field: {field}'}), 400
        
        # Validate question count
        question_count = int(data['question_count'])
        if question_count < 1 or question_count > 50:
            return jsonify({'success': False, 'message': 'Question count must be between 1 and 50'}), 400
        
        # Verify course belongs to teacher
        course = CourseAssignment.query.filter_by(
            id=data['course_assignment_id'],
            teacher_id=teacher_id
        ).first()
        
        if not course:
            return jsonify({'success': False, 'message': 'Course not found'}), 404
        
        # Get documents content
        document_ids = data['document_ids']
        documents = Document.query.filter(
            Document.id.in_(document_ids),
            Document.teacher_id == teacher_id
        ).all()
        
        if not documents:
            return jsonify({'success': False, 'message': 'No documents found'}), 404
        
        # Combine document content
        combined_content = ""
        for doc in documents:
            combined_content += f"\n\n--- {doc.title or doc.original_filename} ---\n"
            content = doc.content or ""
            if content.strip():
                combined_content += content
            else:
                combined_content += "[No content available for this document]"
        
        # Validate that we have meaningful content
        if not combined_content.strip() or len(combined_content.strip()) < 50:
            return jsonify({
                'success': False, 
                'message': 'Selected documents do not contain sufficient content for assignment generation. Please ensure documents have been properly processed and contain text content.'
            }), 400
        
        # Get custom instructions if provided
        custom_instructions = data.get('instructions', '').strip()
        
        # Parse instructions for specific question counts per document
        question_count_instructions = ""
        document_question_mapping = {}
        
        if custom_instructions:
            # Try to extract specific question counts from instructions
            import re
            
            # Create patterns for document names and ordinal positions
            document_patterns = []
            
            # Add patterns for actual document names (partial matching)
            for i, doc in enumerate(documents):
                doc_name = doc.title or doc.original_filename
                # Remove file extensions for better matching
                clean_name = re.sub(r'\.(pdf|docx?|txt)$', '', doc_name, flags=re.IGNORECASE)
                # Create pattern for partial name matching (minimum 3 characters)
                if len(clean_name) >= 3:
                    # Allow partial matching with at least 3 characters
                    # IMPORTANT: escape AFTER slicing to avoid breaking escape sequences
                    for length in range(min(len(clean_name), 10), 2, -1):  # Try longer matches first
                        partial_raw = clean_name[:length]
                        partial_name = re.escape(partial_raw)
                        pattern = rf'(\d+)\s+questions?\s+from\s+(?:the\s+)?(?:document\s+)?{partial_name}'
                        document_patterns.append((pattern, i, clean_name))
            
            # Add patterns for ordinal positions
            ordinal_patterns = [
                (r'(\d+)\s+questions?\s+from\s+(?:the\s+)?first\s+document', 0),
                (r'(\d+)\s+questions?\s+from\s+(?:the\s+)?second\s+document', 1),
                (r'(\d+)\s+questions?\s+from\s+(?:the\s+)?third\s+document', 2),
                (r'(\d+)\s+questions?\s+from\s+(?:the\s+)?fourth\s+document', 3),
                (r'(\d+)\s+questions?\s+from\s+(?:the\s+)?fifth\s+document', 4)
            ]
            
            total_specified_questions = 0
            matched_documents = set()
            
            # First try document name patterns (more specific)
            for pattern, doc_index, doc_name in document_patterns:
                if doc_index not in matched_documents:
                    try:
                        match = re.search(pattern, custom_instructions, re.IGNORECASE)
                    except re.error:
                        match = None
                    if match:
                        count = int(match.group(1))
                        document_question_mapping[doc_index] = count
                        total_specified_questions += count
                        matched_documents.add(doc_index)
                        break
            
            # Then try ordinal patterns for unmatched documents
            for pattern, doc_index in ordinal_patterns:
                if doc_index < len(documents) and doc_index not in matched_documents:
                    try:
                        match = re.search(pattern, custom_instructions, re.IGNORECASE)
                    except re.error:
                        match = None
                    if match:
                        count = int(match.group(1))
                        document_question_mapping[doc_index] = count
                        total_specified_questions += count
                        matched_documents.add(doc_index)
            
            # Handle conflicts between specified counts and total question count
            if document_question_mapping:
                if total_specified_questions > question_count:
                    # Reduce proportionally to fit within the specified question count
                    scale_factor = question_count / total_specified_questions
                    adjusted_mapping = {}
                    adjusted_total = 0
                    
                    for doc_index, count in document_question_mapping.items():
                        adjusted_count = max(1, int(count * scale_factor))  # Ensure at least 1 question
                        adjusted_mapping[doc_index] = adjusted_count
                        adjusted_total += adjusted_count
                    
                    # If we're still over, reduce from largest allocations
                    while adjusted_total > question_count:
                        max_doc = max(adjusted_mapping.keys(), key=lambda k: adjusted_mapping[k])
                        if adjusted_mapping[max_doc] > 1:
                            adjusted_mapping[max_doc] -= 1
                            adjusted_total -= 1
                        else:
                            break
                    
                    document_question_mapping = adjusted_mapping
                    total_specified_questions = adjusted_total
                
                elif total_specified_questions < question_count:
                    # Add remaining questions to documents proportionally
                    remaining = question_count - total_specified_questions
                    doc_indices = list(document_question_mapping.keys())
                    
                    # Distribute remaining questions
                    for i in range(remaining):
                        doc_index = doc_indices[i % len(doc_indices)]
                        document_question_mapping[doc_index] += 1
                    
                    total_specified_questions = question_count
                
                question_count_instructions = f"""
CRITICAL QUESTION COUNT REQUIREMENTS:
The teacher has specified a total of {question_count} questions with specific distribution per document. You MUST follow these requirements precisely:

"""
                for doc_index, count in document_question_mapping.items():
                    if doc_index < len(documents):
                        doc_name = documents[doc_index].title or documents[doc_index].original_filename
                        question_count_instructions += f"- Generate EXACTLY {count} question(s) from '{doc_name}'\n"
                
                question_count_instructions += f"""
TOTAL QUESTIONS TO GENERATE: {question_count}

STRICT ENFORCEMENT RULES:
1. Do NOT generate any additional questions beyond the specified counts
2. Do NOT generate fewer questions than specified
3. Each question must be clearly labeled with which document it comes from
4. Questions must be numbered sequentially (Q1, Q2, Q3, etc.)
5. Distribute marks appropriately across the specified number of questions

DOCUMENT-SPECIFIC QUESTION GENERATION:
"""
                for doc_index, count in document_question_mapping.items():
                    if doc_index < len(documents):
                        doc_name = documents[doc_index].title or documents[doc_index].original_filename
                        question_count_instructions += f"""
From Document: "{doc_name}"
- Generate exactly {count} question(s)
- Base questions ONLY on content from this specific document
- Label questions clearly as coming from this document
"""
        
        # Calculate total questions and marks distribution
        if document_question_mapping:
            total_questions = question_count  # Use the user-specified count
        else:
            total_questions = question_count  # Use the user-specified count
        
        total_marks = int(data['marks'])
        base_marks_per_question = total_marks // total_questions
        remainder_marks = total_marks % total_questions
        
        # Create marks distribution array to handle remainder
        marks_distribution = [base_marks_per_question] * total_questions
        # Distribute remainder marks to first few questions
        for i in range(remainder_marks):
            marks_distribution[i] += 1
        
        # Create a single, explicit prompt for the AI
        format_examples = []
        for i in range(1, total_questions + 1):
            example_marks = marks_distribution[i-1] if i-1 < len(marks_distribution) else base_marks_per_question
            format_examples.append(f"Q{i}. [Question text]. [{example_marks} marks]")

        # Build the final consolidated prompt
        user_prompt = f"""You are an expert assignment creator. Your task is to generate exactly {total_questions} questions based on the provided document content. Follow these rules precisely:

CRITICAL FORMATTING RULES:
1. Generate ONLY the question text - NO numbers, NO marks, NO formatting
2. Do NOT start questions with "Q1.", "1.", "Question 1:", etc.
3. Do NOT add marks like "[3 marks]", "(5 marks)", etc.
4. Each question should be on a new line
5. Write questions as plain text starting directly with the question content

EXAMPLE OF CORRECT FORMAT:
What is the main concept discussed in the document?
Explain the relationship between the two theories mentioned.
Describe the methodology used in the research.

EXAMPLE OF INCORRECT FORMAT (DO NOT DO THIS):
Q1. What is the main concept discussed in the document? [3 marks]
1. Explain the relationship between the two theories mentioned. (3 marks)
Question 1: Describe the methodology used in the research. [3 marks]

{question_count_instructions if document_question_mapping else ''}

DOCUMENT CONTENT:
{combined_content}

Remember: Generate ONLY plain question text, one per line, no numbering, no marks."""
        
        if custom_instructions:
            user_prompt += f"""

TEACHER INSTRUCTIONS: {custom_instructions}"""
        
        user_prompt += f"""

Generate exactly {total_questions} questions as plain text only."""
        
        # Generate assignment using Gemini
        import re
        try:
            raw_questions = ask_gemini(user_prompt)
            print(f"RAW QUESTIONS: {raw_questions}")
            
            if not raw_questions:
                return jsonify({'success': False, 'message': 'Failed to generate assignment content'}), 500

            # Post-process to add numbering and marks
            questions = raw_questions.strip().split('\n')
            formatted_questions = []
            question_index = 0
            for i, question in enumerate(questions):
                if question.strip():
                    # Aggressively strip any existing formatting that might have slipped through
                    stripped_question = question.strip()
                    
                    # Remove question numbers in various formats
                    stripped_question = re.sub(r'^(Q\d+\.?\s*|Question\s*\d+:?\s*|\d+\.?\s*)', '', stripped_question, flags=re.IGNORECASE)
                    
                    # Remove marks in various formats
                    stripped_question = re.sub(r'\s*[\[\(]\s*\d+\s*marks?\s*[\]\)]\s*', '', stripped_question, flags=re.IGNORECASE)
                    stripped_question = re.sub(r'\s*\(\s*\d+\s*marks?\s*\)\s*', '', stripped_question, flags=re.IGNORECASE)
                    stripped_question = re.sub(r'\s*\[\s*\d+\s*marks?\s*\]\s*', '', stripped_question, flags=re.IGNORECASE)
                    
                    # Clean up any extra whitespace
                    stripped_question = re.sub(r'\s+', ' ', stripped_question).strip()
                    
                    if stripped_question:  # Only add non-empty questions
                        # Use distributed marks for this question
                        question_marks = marks_distribution[question_index] if question_index < len(marks_distribution) else base_marks_per_question
                        formatted_questions.append(f"Q{question_index+1}. {stripped_question} [{question_marks} marks]")
                        question_index += 1
            
            assignment_content = "\n".join(formatted_questions)
            
        except Exception as gemini_error:
            return jsonify({'success': False, 'message': f'Error generating assignment: {str(gemini_error)}'}), 500
        
        # Parse due date
        due_date = datetime.fromisoformat(data['due_date'].replace('Z', '+00:00'))
        
        # Create assignment record
        assignment = Assignment(
            title=data['title'],
            content=assignment_content,
            marks=int(data['marks']),
            due_date=due_date,
            teacher_id=teacher_id,
            course_assignment_id=data['course_assignment_id'],
            session=course.session,
            course_name=course.course_name,
            document_ids=json.dumps(document_ids),
            shared_with_students=False
        )
        
        db.session.add(assignment)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Assignment generated successfully!',
            'assignment_id': assignment.id
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/assignments')
@login_required
@role_required('teacher')
def get_teacher_assignments():
    """Get all assignments created by the current teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignments = Assignment.query.filter_by(teacher_id=teacher_id).order_by(Assignment.created_at.desc()).all()
        
        assignments_data = [{
            'id': assignment.id,
            'title': assignment.title,
            'course_name': assignment.course_name,
            'session': assignment.session,
            'marks': assignment.marks,
            'due_date': assignment.due_date.isoformat(),
            'shared_with_students': assignment.shared_with_students,
            'created_at': assignment.created_at.isoformat()
        } for assignment in assignments]
        
        return jsonify({
            'success': True,
            'assignments': assignments_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment/<int:assignment_id>/toggle_share', methods=['POST'])
@login_required
@role_required('teacher')
def toggle_assignment_share(assignment_id):
    """Toggle assignment sharing with students"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        assignment.shared_with_students = not assignment.shared_with_students
        db.session.commit()

        if assignment.shared_with_students:
            try:
                enrollments = CourseStudentAssignment.query.filter_by(course_assignment_id=assignment.course_assignment_id).all()
                message = f"Assignment: {assignment.title}"
                for e in enrollments:
                    n = StudentNotification(
                        student_id=e.student_id,
                        course_assignment_id=assignment.course_assignment_id,
                        message=message,
                        is_read=False
                    )
                    db.session.add(n)
                db.session.commit()
            except Exception:
                db.session.rollback()
        else:
            try:
                message = f"Assignment: {assignment.title}"
                db.session.query(StudentNotification).filter(
                    StudentNotification.course_assignment_id == assignment.course_assignment_id,
                    StudentNotification.message == message
                ).delete(synchronize_session=False)
                db.session.commit()
            except Exception:
                db.session.rollback()
        
        return jsonify({
            'success': True,
            'shared': assignment.shared_with_students,
            'message': f'Assignment {"shared with" if assignment.shared_with_students else "hidden from"} students'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment/<int:assignment_id>/delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_assignment(assignment_id):
    """Delete an assignment"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        assignment_title = assignment.title
        
        # First, delete all comments for all submissions of this assignment
        submissions = AssignmentSubmission.query.filter_by(assignment_id=assignment_id).all()
        for submission in submissions:
            # Delete all comments for this submission
            AssignmentComment.query.filter_by(submission_id=submission.id).delete()
        
        # Then delete all submissions for this assignment
        AssignmentSubmission.query.filter_by(assignment_id=assignment_id).delete()
        
        # Finally, delete the assignment itself
        db.session.delete(assignment)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Assignment "{assignment_title}" deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/assignment/<int:assignment_id>/view')
@login_required
@role_required('teacher')
def view_assignment(assignment_id):
    """View assignment details in a new tab"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return "Assignment not found", 404
        
        # Process assignment content exactly like PDF generation
        import re
        content_lines = assignment.content.split('\n')
        processed_lines = []
        
        for line in content_lines:
            line = line.strip()
            # Skip introductory phrases (same as PDF)
            if line and not any(line.lower().startswith(phrase) for phrase in [
                'this document describes', 'according to document', 'this assignment contains',
                'please answer', 'instructions:', 'note:', 'based on the provided document',
                'from the uploaded material', 'assignment overview:', 'assignment instructions:',
                'here are', 'based on'
            ]):
                # Only include lines that start with Q or numbers (questions)
                if line.startswith('Q') or re.match(r'^\d+\.', line):
                    # Format question numbers and marks for HTML display
                    line = re.sub(r'^(Q\d+\.|\d+\.)', r'<span class="question-number">\1</span>', line)
                    line = re.sub(r'(\[\d+\s*marks?\])', r'<span class="marks">\1</span>', line)
                    line = re.sub(r'(\(\d+\s*marks?\))', r'<span class="marks">\1</span>', line)
                    processed_lines.append(line)
        
        return render_template('assignment_view.html', 
                             assignment=assignment,
                             processed_lines=processed_lines)
        
    except Exception as e:
        return f"Error loading assignment: {str(e)}", 500

@app.route('/api/assignment/<int:assignment_id>/download')
@login_required
@role_required('teacher')
def download_assignment_pdf(assignment_id):
    """Download assignment as PDF"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Normal'],
            fontSize=14,
            spaceAfter=8,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        
        # Assignment Title
        title_style = ParagraphStyle(
            'AssignmentTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(assignment.title, title_style))
        
        # Course Information
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Course:</b> {assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Total Marks:</b> {assignment.marks}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {assignment.session}", info_style))
        story.append(Paragraph(f"<b>Due Date:</b> {assignment.due_date.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Process assignment content to remove unnecessary phrases
        content_lines = assignment.content.split('\n')
        processed_content = []
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Skip unnecessary descriptive phrases
            skip_phrases = [
                'this document describes',
                'according to document',
                'this assignment contains',
                'please answer',
                'instructions:',
                'note:',
                'based on the provided document',
                'from the uploaded material',
                'assignment overview:',
                'assignment instructions:'
            ]
            
            # Check if line contains any skip phrases
            should_skip = any(phrase in line.lower() for phrase in skip_phrases)
            
            if not should_skip and (line.startswith('Q') or line.startswith('1.') or line.startswith('2.') or 
                                   line.startswith('3.') or line.startswith('4.') or line.startswith('5.')):
                processed_content.append(line)
        
        # Display assignment content with proper formatting
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=15,
            leftIndent=0,  # Remove indentation for better alignment
            alignment=0  # Left alignment
        )
        
        for line in processed_content:
            if line.strip():
                # Format question numbers and marks in bold
                formatted_line = re.sub(r'^(Q\d+\.|\d+\.)', r'<b>\1</b>', line)
                formatted_line = re.sub(r'(\[\d+\s*marks?\])', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                formatted_line = re.sub(r'(\(\d+\s*marks?\))', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                
                story.append(Paragraph(formatted_line, question_style))
        
        story.append(Spacer(1, 30))
        
        # Red note at the end
        note_style = ParagraphStyle(
            'NoteStyle',
            parent=styles['Normal'],
            fontSize=12,
            textColor=colors.red,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph("<b>Note: Duplicate assignments will not be accepted.</b>", note_style))
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{assignment.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment/<int:assignment_id>/view')
@login_required
@role_required('teacher')
def view_assignment_pdf(assignment_id):
    """View assignment PDF inline in browser"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Normal'],
            fontSize=14,
            spaceAfter=8,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        
        # Assignment Title
        title_style = ParagraphStyle(
            'AssignmentTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(assignment.title, title_style))
        
        # Course Information
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Course:</b> {assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Total Marks:</b> {assignment.marks}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {assignment.session}", info_style))
        story.append(Paragraph(f"<b>Due Date:</b> {assignment.due_date.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Process assignment content to remove unnecessary phrases
        content_lines = assignment.content.split('\n')
        processed_content = []
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Skip unnecessary descriptive phrases
            skip_phrases = [
                'this document describes',
                'according to document',
                'this assignment contains',
                'please answer',
                'instructions:',
                'note:',
                'based on the provided document',
                'from the uploaded material',
                'assignment overview:',
                'assignment instructions:'
            ]
            
            # Check if line contains any skip phrases
            should_skip = any(phrase in line.lower() for phrase in skip_phrases)
            
            if not should_skip and (line.startswith('Q') or line.startswith('1.') or line.startswith('2.') or 
                                   line.startswith('3.') or line.startswith('4.') or line.startswith('5.')):
                processed_content.append(line)
        
        # Display assignment content with proper formatting
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=15,
            leftIndent=0,  # Remove indentation for better alignment
            alignment=0  # Left alignment
        )
        
        for line in processed_content:
            if line.strip():
                # Format question numbers and marks in bold
                formatted_line = re.sub(r'^(Q\d+\.|\d+\.)', r'<b>\1</b>', line)
                formatted_line = re.sub(r'(\[\d+\s*marks?\])', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                formatted_line = re.sub(r'(\(\d+\s*marks?\))', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                
                story.append(Paragraph(formatted_line, question_style))
        
        story.append(Spacer(1, 30))
        
        # Red note at the end
        note_style = ParagraphStyle(
            'NoteStyle',
            parent=styles['Normal'],
            fontSize=12,
            textColor=colors.red,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph("<b>Note: Duplicate assignments will not be accepted.</b>", note_style))
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=False,  # This makes it open in browser instead of downloading
            download_name=f"{assignment.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment/<int:assignment_id>/generate_solution', methods=['POST'])
@login_required
@role_required('teacher')
def generate_assignment_solution(assignment_id):
    """Generate solution for a specific assignment using AI"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get the assignment
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Check if solution already exists
        existing_solution = AssignmentSolution.query.filter_by(
            assignment_id=assignment_id,
            teacher_id=teacher_id
        ).first()
        
        if existing_solution:
            return jsonify({'success': False, 'message': 'Solution already exists for this assignment'}), 400
        
        # Get documents used for the assignment
        document_ids = json.loads(assignment.document_ids)
        documents = Document.query.filter(
            Document.id.in_(document_ids),
            Document.teacher_id == teacher_id
        ).all()
        
        if not documents:
            return jsonify({'success': False, 'message': 'No documents found for this assignment'}), 404
        
        # Combine document content
        combined_content = ""
        for doc in documents:
            combined_content += f"\n\n--- {doc.title or doc.original_filename} ---\n"
            content = doc.content or ""
            if content.strip():
                combined_content += content
            else:
                combined_content += "[No content available for this document]"
        
        # Generate solution using AI
        solution_prompt = f"""
        Based on the following assignment and the provided documents, generate a comprehensive solution.
        
        Assignment Title: {assignment.title}
        Assignment Content:
        {assignment.content}
        
        Document Content:
        {combined_content}
        
        Please provide detailed solutions for each question in the assignment. Include:
        1. Clear, step-by-step answers
        2. Relevant explanations and reasoning
        3. Professional formatting suitable for students

        Important constraints:
        - Do not include any citations, references, source links, DOIs, or document IDs.
        - Do not add a separate 'References' or 'Bibliography' section.
        - Use clean formatting. Bold the question text/headings.
        """
        
        try:
            solution_content = ask_gemini(solution_prompt)
        except Exception as gemini_error:
            return jsonify({'success': False, 'message': f'Error generating solution: {str(gemini_error)}'}), 500
        
        # Create solution record
        solution = AssignmentSolution(
            assignment_id=assignment_id,
            title=f"Solution: {assignment.title}",
            content=solution_content,
            teacher_id=teacher_id,
            shared_with_students=False
        )
        
        db.session.add(solution)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Solution generated successfully!',
            'solution_id': solution.id
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/assignment_solutions')
@login_required
@role_required('teacher')
def get_teacher_assignment_solutions():
    """Get all assignment solutions created by the current teacher, grouped by session"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Fetch all solutions and order them by session and then by generation date
        solutions = AssignmentSolution.query.filter_by(teacher_id=teacher_id).join(Assignment).order_by(Assignment.session.desc(), AssignmentSolution.generated_at.desc()).all()
        
        # Instead of grouping by session, return a flat list of solutions
        solution_list = []
        for solution in solutions:
            solution_list.append({
                'id': solution.id,
                'title': solution.title,
                'assignment_title': solution.assignment.title,
                'course_name': solution.assignment.course_name,
                'session': solution.assignment.session,  # Include session directly
                'shared_with_students': solution.shared_with_students,
                'generated_at': solution.generated_at.isoformat(),
                'shared_at': solution.shared_at.isoformat() if solution.shared_at else None
            })
        
        return jsonify({
            'success': True,
            'solutions': solution_list
        })
        
    except Exception as e:
        # Log the error for debugging
        app.logger.error(f"Error fetching assignment solutions for teacher {current_user.id}: {e}")
        return jsonify({'success': False, 'message': 'An unexpected error occurred.'}), 500

        return jsonify({'success': True, 'message': 'Solution deleted successfully'})

    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500



@app.route('/solution/<int:solution_id>/view')
@login_required
@role_required('teacher')
def view_assignment_solution(solution_id):
    """View assignment solution in browser"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        solution = AssignmentSolution.query.filter_by(
            id=solution_id,
            teacher_id=teacher_id
        ).first()
        
        if not solution:
            return "Solution not found", 404
        
        # Process solution content for display using the same logic as PDF
        formatted_paragraphs = process_solution_content_for_pdf(solution.content)
        processed_lines = []
        
        # Convert formatted paragraphs back to lines for template processing
        for content_type, content_text in formatted_paragraphs:
            if content_type == 'question_header':
                # "<b>Question N:</b> Title" -> "N. Title"
                match = re.match(r'^<b>\s*Question\s*(\d+)\s*:?\s*</b>\s*(.*)$', content_text, flags=re.IGNORECASE)
                if match:
                    number = match.group(1)
                    text = match.group(2).strip()
                    processed_lines.append(f"{number}. {text}" if text else f"{number}.")
                else:
                    processed_lines.append(content_text)
            elif content_type == 'question_text':
                # Append any extra question text
                processed_lines.append(content_text)
            elif content_type == 'answer':
                processed_lines.append(f"Answer: {content_text}")
            elif content_type == 'bullet':
                processed_lines.append(content_text)
            # spacers are skipped
        
        return render_template('assignment_view.html', 
                             assignment=solution.assignment,
                             solution=solution,
                             processed_lines=processed_lines,
                             is_solution=True)
        
    except Exception as e:
        return f"Error loading solution: {str(e)}", 500

@app.route('/api/solution/<int:solution_id>/download')
@login_required
@role_required('teacher')
def download_assignment_solution_pdf(solution_id):
    """Download assignment solution as PDF"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        solution = AssignmentSolution.query.filter_by(
            id=solution_id,
            teacher_id=teacher_id
        ).first()
        
        if not solution:
            return jsonify({'success': False, 'message': 'Solution not found'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header - remove asterisks and hashes from title
        clean_title = remove_asterisks_and_hashes(solution.title)
        title_style = ParagraphStyle(
            'SolutionTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(clean_title, title_style))
        
        # Assignment Information - remove asterisks and hashes from assignment title
        clean_assignment_title = remove_asterisks_and_hashes(solution.assignment.title)
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Assignment:</b> {clean_assignment_title}", info_style))
        story.append(Paragraph(f"<b>Course:</b> {solution.assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {solution.assignment.session}", info_style))
        story.append(Paragraph(f"<b>Generated:</b> {solution.generated_at.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Solution content - process with new formatting
        formatted_paragraphs = process_solution_content_for_pdf(solution.content)
        
        # Define styles for different content types
        question_header_style = ParagraphStyle(
            'QuestionHeaderStyle',
            parent=styles['Normal'],
            fontSize=14,
            spaceAfter=8,
            leftIndent=0,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'
        )
        
        # Make question text bold and readable indent
        question_text_style = ParagraphStyle(
            'QuestionTextStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            leftIndent=20,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'
        )
        
        answer_style = ParagraphStyle(
            'AnswerStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=8,
            leftIndent=20,
            alignment=0  # Left alignment
        )
        
        bullet_style = ParagraphStyle(
            'BulletStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=4,
            leftIndent=40,
            bulletIndent=20,
            alignment=0  # Left alignment
        )
        
        # Add formatted content to story
        for content_type, content_text in formatted_paragraphs:
            if content_type == 'question_header':
                story.append(Paragraph(content_text, question_header_style))
            elif content_type == 'question_text':
                story.append(Paragraph(content_text, question_text_style))
            elif content_type == 'answer':
                story.append(Paragraph(content_text, answer_style))
            elif content_type == 'bullet':
                story.append(Paragraph(content_text, bullet_style))
            elif content_type == 'table':
                # Create table from the processed rows
                table_data = content_text  # content_text is the processed_rows list
                
                # Calculate intelligent column widths based on content length
                if table_data:
                    num_cols = len(table_data[0]) if table_data[0] else 1
                    # Available width: page width minus margins (letter size: 8.5" - 2" margins = 6.5")
                    available_width = 6.5 * inch
                    
                    # Calculate content-based column widths
                    col_lengths = []
                    for col_idx in range(num_cols):
                        max_length = 0
                        for row in table_data:
                            if col_idx < len(row):
                                cell_length = len(str(row[col_idx]))
                                max_length = max(max_length, cell_length)
                        col_lengths.append(max_length)
                    
                    # Calculate proportional widths with minimum and maximum constraints
                    total_length = sum(col_lengths)
                    if total_length > 0:
                        col_widths = []
                        min_width = 0.8 * inch  # Minimum column width
                        max_width = 2.5 * inch  # Maximum column width
                        
                        for length in col_lengths:
                            # Calculate proportional width
                            proportional_width = (length / total_length) * available_width
                            # Apply constraints
                            width = max(min_width, min(max_width, proportional_width))
                            col_widths.append(width)
                        
                        # Adjust if total exceeds available width
                        total_width = sum(col_widths)
                        if total_width > available_width:
                            scale_factor = available_width / total_width
                            col_widths = [w * scale_factor for w in col_widths]
                    else:
                        # Fallback to equal distribution
                        col_width = available_width / num_cols
                        col_widths = [col_width] * num_cols
                else:
                    col_widths = None
                
                # Create table with intelligent column widths
                table = Table(table_data, colWidths=col_widths)
                # Convert table data to Paragraph objects for better text wrapping
                wrapped_table_data = []
                for row_idx, row in enumerate(table_data):
                    wrapped_row = []
                    for cell in row:
                        # Create paragraph style for text wrapping
                        if row_idx == 0:  # Header row
                            cell_style = ParagraphStyle(
                                'TableHeader',
                                fontName='Helvetica-Bold',
                                fontSize=9,
                                alignment=1,  # Center alignment
                                textColor=colors.black,
                                leading=11
                            )
                        else:  # Data rows
                            cell_style = ParagraphStyle(
                                'TableCell',
                                fontName='Helvetica',
                                fontSize=8,
                                alignment=0,  # Left alignment
                                textColor=colors.black,
                                leading=10,
                                wordWrap='LTR'
                            )
                        
                        # Wrap text in Paragraph for automatic text wrapping
                        wrapped_cell = Paragraph(str(cell), cell_style)
                        wrapped_row.append(wrapped_cell)
                    wrapped_table_data.append(wrapped_row)
                
                # Recreate table with wrapped content
                table = Table(wrapped_table_data, colWidths=col_widths)
                table.setStyle(TableStyle([
                    # Header row styling
                    ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                    ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
                    
                    # Data rows styling
                    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
                    ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                    ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                    ('VALIGN', (0, 1), (-1, -1), 'TOP'),  # Top alignment for better readability
                    
                    # Grid styling
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
                    
                    # Optimized padding for text wrapping
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                ]))
                
                # Add some space before and after the table
                story.append(Spacer(1, 8))
                story.append(table)
                story.append(Spacer(1, 8))
                
            elif content_type == 'spacer':
                story.append(Spacer(1, 12))  # Add blank line between questions
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{solution.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/solution/<int:solution_id>/delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_assignment_solution(solution_id):
    """Delete an assignment solution"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        solution = AssignmentSolution.query.filter_by(
            id=solution_id,
            teacher_id=teacher_id
        ).first()
        
        if not solution:
            return jsonify({'success': False, 'message': 'Solution not found'}), 404
        
        solution_title = solution.title
        
        db.session.delete(solution)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Solution "{solution_title}" deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/solution/<int:solution_id>/view')
@login_required
@role_required('teacher')
def view_assignment_solution_pdf(solution_id):
    """View assignment solution as PDF in browser"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        solution = AssignmentSolution.query.filter_by(
            id=solution_id,
            teacher_id=teacher_id
        ).first()
        
        if not solution:
            return jsonify({'success': False, 'message': 'Solution not found'}), 404
        
        # Create PDF in memory (same logic as download endpoint)
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header - remove asterisks and hashes from title
        clean_title = remove_asterisks_and_hashes(solution.title)
        title_style = ParagraphStyle(
            'SolutionTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(clean_title, title_style))
        
        # Assignment Information - remove asterisks and hashes from assignment title
        clean_assignment_title = remove_asterisks_and_hashes(solution.assignment.title)
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Assignment:</b> {clean_assignment_title}", info_style))
        story.append(Paragraph(f"<b>Course:</b> {solution.assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {solution.assignment.session}", info_style))
        story.append(Paragraph(f"<b>Generated:</b> {solution.generated_at.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Solution content - process with new formatting
        formatted_paragraphs = process_solution_content_for_pdf(solution.content)
        
        # Define styles for different content types
        question_header_style = ParagraphStyle(
            'QuestionHeaderStyle',
            parent=styles['Normal'],
            fontSize=14,
            spaceAfter=8,
            leftIndent=0,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'
        )
        
        question_text_style = ParagraphStyle(
            'QuestionTextStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            leftIndent=20,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'
        )
        
        answer_style = ParagraphStyle(
            'AnswerStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=8,
            leftIndent=20,
            alignment=0  # Left alignment
        )
        
        bullet_style = ParagraphStyle(
            'BulletStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=4,
            leftIndent=40,
            bulletIndent=20,
            alignment=0  # Left alignment
        )
        
        # Add formatted content to story
        for content_type, content_text in formatted_paragraphs:
            if content_type == 'question_header':
                story.append(Paragraph(content_text, question_header_style))
            elif content_type == 'question_text':
                story.append(Paragraph(content_text, question_text_style))
            elif content_type == 'answer':
                story.append(Paragraph(content_text, answer_style))
            elif content_type == 'bullet':
                story.append(Paragraph(content_text, bullet_style))
            elif content_type == 'table':
                # Create table from the processed rows
                table_data = content_text  # content_text is the processed_rows list
                
                # Calculate intelligent column widths based on content length
                if table_data:
                    num_cols = len(table_data[0]) if table_data[0] else 1
                    # Available width: page width minus margins (letter size: 8.5" - 2" margins = 6.5")
                    available_width = 6.5 * inch
                    
                    # Calculate content-based column widths
                    col_lengths = []
                    for col_idx in range(num_cols):
                        max_length = 0
                        for row in table_data:
                            if col_idx < len(row):
                                cell_length = len(str(row[col_idx]))
                                max_length = max(max_length, cell_length)
                        col_lengths.append(max_length)
                    
                    # Calculate proportional widths with minimum and maximum constraints
                    total_length = sum(col_lengths)
                    if total_length > 0:
                        col_widths = []
                        min_width = 0.8 * inch  # Minimum column width
                        max_width = 2.5 * inch  # Maximum column width
                        
                        for length in col_lengths:
                            # Calculate proportional width
                            proportional_width = (length / total_length) * available_width
                            # Apply constraints
                            width = max(min_width, min(max_width, proportional_width))
                            col_widths.append(width)
                        
                        # Adjust if total exceeds available width
                        total_width = sum(col_widths)
                        if total_width > available_width:
                            scale_factor = available_width / total_width
                            col_widths = [w * scale_factor for w in col_widths]
                    else:
                        # Fallback to equal distribution
                        col_width = available_width / num_cols
                        col_widths = [col_width] * num_cols
                else:
                    col_widths = None
                
                # Create table with intelligent column widths
                table = Table(table_data, colWidths=col_widths)
                # Convert table data to Paragraph objects for better text wrapping
                wrapped_table_data = []
                for row_idx, row in enumerate(table_data):
                    wrapped_row = []
                    for cell in row:
                        # Create paragraph style for text wrapping
                        if row_idx == 0:  # Header row
                            cell_style = ParagraphStyle(
                                'TableHeader',
                                fontName='Helvetica-Bold',
                                fontSize=9,
                                alignment=1,  # Center alignment
                                textColor=colors.black,
                                leading=11
                            )
                        else:  # Data rows
                            cell_style = ParagraphStyle(
                                'TableCell',
                                fontName='Helvetica',
                                fontSize=8,
                                alignment=0,  # Left alignment
                                textColor=colors.black,
                                leading=10,
                                wordWrap='LTR'
                            )
                        
                        # Wrap text in Paragraph for automatic text wrapping
                        wrapped_cell = Paragraph(str(cell), cell_style)
                        wrapped_row.append(wrapped_cell)
                    wrapped_table_data.append(wrapped_row)
                
                # Recreate table with wrapped content
                table = Table(wrapped_table_data, colWidths=col_widths)
                table.setStyle(TableStyle([
                    # Header row styling
                    ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                    ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
                    
                    # Data rows styling
                    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
                    ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                    ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                    ('VALIGN', (0, 1), (-1, -1), 'TOP'),  # Top alignment for better readability
                    
                    # Grid styling
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
                    
                    # Optimized padding for text wrapping
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                ]))
                
                # Add some space before and after the table
                story.append(Spacer(1, 8))
                story.append(table)
                story.append(Spacer(1, 8))
                
            elif content_type == 'spacer':
                story.append(Spacer(1, 12))  # Add blank line between questions
        
        doc.build(story)
        buffer.seek(0)
        
        # Return PDF for viewing in browser (not as attachment)
        return send_file(
            buffer,
            as_attachment=False,  # This is the key difference - allows viewing in browser
            download_name=f"{solution.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/solution/<int:solution_id>/toggle_share', methods=['POST'])
@login_required
@role_required('teacher')
def toggle_solution_share(solution_id):
    """Toggle solution sharing with students"""
    try:
        from datetime import datetime
        
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        solution = AssignmentSolution.query.filter_by(
            id=solution_id,
            teacher_id=teacher_id
        ).first()
        
        if not solution:
            return jsonify({'success': False, 'message': 'Solution not found'}), 404
        
        # Toggle sharing status
        solution.shared_with_students = not solution.shared_with_students
        if solution.shared_with_students:
            solution.shared_at = datetime.utcnow()
            try:
                assignment = solution.assignment
                enrollments = CourseStudentAssignment.query.filter_by(course_assignment_id=assignment.course_assignment_id).all()
                message = f"Solution: {solution.title}"
                for e in enrollments:
                    n = StudentNotification(
                        student_id=e.student_id,
                        course_assignment_id=assignment.course_assignment_id,
                        message=message,
                        is_read=False
                    )
                    db.session.add(n)
                db.session.commit()
            except Exception:
                db.session.rollback()
        else:
            solution.shared_at = None
            try:
                assignment = solution.assignment
                message = f"Solution: {solution.title}"
                db.session.query(StudentNotification).filter(
                    StudentNotification.course_assignment_id == assignment.course_assignment_id,
                    StudentNotification.message == message
                ).delete(synchronize_session=False)
                db.session.commit()
            except Exception:
                db.session.rollback()
        
        db.session.commit()
        
        action = "shared" if solution.shared_with_students else "unshared"
        return jsonify({
            'success': True,
            'message': f'Solution {action} successfully!',
            'shared_with_students': solution.shared_with_students
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/submitted_assignments')
@login_required
@role_required('teacher')
def get_teacher_submitted_assignments():
    """Get all submitted assignments for the teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get all assignments created by this teacher that have submissions
        assignments_with_submissions = db.session.query(Assignment).join(
            AssignmentSubmission, Assignment.id == AssignmentSubmission.assignment_id
        ).filter(Assignment.teacher_id == teacher_id).distinct().all()
        
        submissions_data = []
        for assignment in assignments_with_submissions:
            for submission in assignment.submissions:
                # Get student info
                student = Student.query.get(submission.student_id)
                
                # Get comments for this submission
                comments = AssignmentComment.query.filter_by(submission_id=submission.id).all()
                comments_data = [{
                    'id': comment.id,
                    'comment_text': comment.comment_text,
                    'created_at': comment.created_at.strftime('%Y-%m-%d %H:%M:%S')
                } for comment in comments]
                
                submissions_data.append({
                    'id': submission.id,
                    'assignment_id': assignment.id,
                    'assignment_title': assignment.title,
                    'student_name': student.name if student else 'Unknown',
                    'student_roll_no': student.roll_no if student else 'Unknown',
                    'session': assignment.session,
                    'course_name': assignment.course_name,
                    'original_filename': submission.original_filename,
                    'submitted_at': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S'),
                    'student_comment': submission.student_comment,  # Include student comment
                    'comments': comments_data,
                    'is_verified': submission.is_verified,
                    'verified_at': submission.verified_at.strftime('%Y-%m-%d %H:%M:%S') if submission.verified_at else None,
                    'verified_by': submission.verified_by,
                    # Auto grading information
                    'is_auto_graded': submission.is_auto_graded,
                    'auto_grade_score': submission.auto_grade_score,
                    'auto_grade_feedback': submission.auto_grade_feedback,
                    'auto_graded_at': submission.auto_graded_at.strftime('%Y-%m-%d %H:%M:%S') if submission.auto_graded_at else None,
                    'auto_graded_by': submission.auto_graded_by,
                    'total_marks': assignment.marks
                })
        
        # Group by session
        grouped_submissions = {}
        for submission in submissions_data:
            session = submission['session']
            if session not in grouped_submissions:
                grouped_submissions[session] = []
            grouped_submissions[session].append(submission)
        
        return jsonify({
            'success': True,
            'submissions': grouped_submissions
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/check_new_submissions')
@login_required
@role_required('teacher')
def check_new_submissions():
    """Check for new assignment submissions since last check"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get the last check time from session or use 5 minutes ago as default
        last_check = session.get('last_submission_check')
        if not last_check:
            # Default to 5 minutes ago for first check
            last_check = datetime.now() - timedelta(minutes=5)
        else:
            last_check = datetime.fromisoformat(last_check)
        
        # Count new submissions since last check
        new_submissions_count = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            Assignment.teacher_id == teacher_id,
            AssignmentSubmission.submitted_at > last_check
        ).count()
        
        # Update last check time in session
        session['last_submission_check'] = datetime.now().isoformat()
        
        return jsonify({
            'success': True,
            'has_new_submissions': new_submissions_count > 0,
            'new_submissions_count': new_submissions_count
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/check_new_quiz_submissions')
@login_required
@role_required('teacher')
def check_new_quiz_submissions():
    try:
        teacher_id = int(current_user.id[8:]) if isinstance(current_user.id, str) and current_user.id.startswith('teacher_') else int(current_user.id)
        last_check = session.get('last_quiz_submission_check')
        if not last_check:
            last_check = datetime.now() - timedelta(minutes=5)
        else:
            last_check = datetime.fromisoformat(last_check)

        quiz_ids_q = db.session.query(Quiz.id).filter((Quiz.teacher_id == teacher_id) | (Quiz.created_by == teacher_id))
        try:
            teacher_course_ids = [cid for (cid,) in db.session.query(CourseAssignment.id).filter(CourseAssignment.teacher_id == teacher_id).all()]
            if teacher_course_ids:
                extra_q = db.session.query(Quiz.id).filter(Quiz.course_assignment_id.in_(teacher_course_ids))
                quiz_ids_q = quiz_ids_q.union(extra_q)
        except Exception:
            pass
        quiz_ids = [qid for (qid,) in quiz_ids_q.all()]

        count = 0
        if quiz_ids:
            count += db.session.query(StudentQuizResult).filter(
                StudentQuizResult.quiz_id.in_(quiz_ids),
                StudentQuizResult.completed_at > last_check
            ).count()
            count += db.session.query(QuizResult).filter(
                QuizResult.quiz_id.in_(quiz_ids),
                QuizResult.completed_at > last_check
            ).count()

        session['last_quiz_submission_check'] = datetime.now().isoformat()
        return jsonify({'success': True, 'has_new_submissions': count > 0, 'new_submissions_count': count})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment_submission/<int:submission_id>/download')
@login_required
@role_required('teacher')
def download_assignment_submission(submission_id):
    """Download a submitted assignment file"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get the submission and verify it belongs to this teacher's assignment
        submission = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            AssignmentSubmission.id == submission_id,
            Assignment.teacher_id == teacher_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'Submission not found'}), 404
        
        file_path = submission.file_path
        if not os.path.exists(file_path):
            return jsonify({'success': False, 'message': 'File not found'}), 404
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=submission.original_filename
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/check_similarity', methods=['POST'])
@login_required
@role_required('teacher')
def check_similarity():
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)

        data = request.get_json()
        submission_ids = data.get('submission_ids', [])
        threshold = float(data.get('threshold', 15))

        if not submission_ids or len(submission_ids) < 2:
            return jsonify({'success': False, 'message': 'Select at least 2 submissions'}), 400

        submissions = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            AssignmentSubmission.id.in_(submission_ids),
            Assignment.teacher_id == teacher_id
        ).all()

        if len(submissions) < 2:
            return jsonify({'success': False, 'message': 'No valid submissions found'}), 404

        texts = {}
        for s in submissions:
            text = extract_text_from_file(s.file_path, s.original_filename)
            if not text or text.startswith('ERROR'):
                text = ''
            texts[s.id] = text

        def _tokens(text):
            return _re.findall(r"\w+", (text or '').lower())

        def _jaccard(a_tokens, b_tokens):
            s1, s2 = set(a_tokens), set(b_tokens)
            if not s1 or not s2:
                return 0.0
            return (len(s1 & s2) / len(s1 | s2)) * 100.0

        def sim(a, b):
            a_t = _tokens(a)
            b_t = _tokens(b)
            return _jaccard(a_t, b_t)

        matches = []
        for i in range(len(submissions)):
            for j in range(i + 1, len(submissions)):
                s1 = submissions[i]
                s2 = submissions[j]
                p = sim(texts[s1.id], texts[s2.id])
                if p >= threshold:
                    student1 = Student.query.get(s1.student_id)
                    student2 = Student.query.get(s2.student_id)
                    assignment = s1.assignment
                    existing = CopiedAssignment.query.filter(
                        CopiedAssignment.teacher_id == teacher_id,
                        CopiedAssignment.submission_id_a == s1.id,
                        CopiedAssignment.submission_id_b == s2.id
                    ).first()
                    if existing:
                        existing.similarity_percentage = p
                        existing.created_at = datetime.utcnow()
                    else:
                        reverse = CopiedAssignment.query.filter(
                            CopiedAssignment.teacher_id == teacher_id,
                            CopiedAssignment.submission_id_a == s2.id,
                            CopiedAssignment.submission_id_b == s1.id
                        ).first()
                        if reverse:
                            reverse.similarity_percentage = p
                            reverse.created_at = datetime.utcnow()
                        else:
                            rec = CopiedAssignment(
                                teacher_id=teacher_id,
                                session=assignment.session,
                                assignment_id=assignment.id,
                                submission_id_a=s1.id,
                                submission_id_b=s2.id,
                                similarity_percentage=p
                            )
                            db.session.add(rec)

                    matches.append({
                        'submission_id_a': s1.id,
                        'submission_id_b': s2.id,
                        'student_a': {
                            'name': student1.name if student1 else 'Unknown',
                            'roll_no': student1.roll_no if student1 else ''
                        },
                        'student_b': {
                            'name': student2.name if student2 else 'Unknown',
                            'roll_no': student2.roll_no if student2 else ''
                        },
                        'assignment_title': assignment.title,
                        'session': assignment.session,
                        'course_name': assignment.course_name,
                        'similarity_percentage': round(p, 2)
                    })

        db.session.commit()

        return jsonify({'success': True, 'matches': matches})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/copied_assignments')
@login_required
@role_required('teacher')
def get_copied_assignments():
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)

        pairs = CopiedAssignment.query.filter_by(teacher_id=teacher_id).order_by(CopiedAssignment.created_at.desc()).all()
        data = []
        for p in pairs:
            s1 = p.submission_a
            s2 = p.submission_b
            student1 = Student.query.get(s1.student_id) if s1 else None
            student2 = Student.query.get(s2.student_id) if s2 else None
            assignment = p.assignment
            data.append({
                'id': p.id,
                'session': p.session,
                'course_name': assignment.course_name if assignment else '',
                'assignment_title': assignment.title if assignment else '',
                'submission_id_a': p.submission_id_a,
                'submission_id_b': p.submission_id_b,
                'student_a': {
                    'name': student1.name if student1 else 'Unknown',
                    'roll_no': student1.roll_no if student1 else ''
                },
                'student_b': {
                    'name': student2.name if student2 else 'Unknown',
                    'roll_no': student2.roll_no if student2 else ''
                },
                'similarity_percentage': round(p.similarity_percentage, 2),
                'created_at': p.created_at.strftime('%Y-%m-%d %H:%M:%S')
            })

        grouped = {}
        for item in data:
            s = item['session']
            grouped.setdefault(s, []).append(item)

        return jsonify({'success': True, 'copied_assignments': grouped})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/copied_assignment/<int:pair_id>/delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_copied_assignment(pair_id):
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)

        pair = CopiedAssignment.query.filter_by(id=pair_id, teacher_id=teacher_id).first()
        if not pair:
            return jsonify({'success': False, 'message': 'Copied assignment pair not found'}), 404

        db.session.delete(pair)
        db.session.commit()

        return jsonify({'success': True, 'message': 'Copied submission pair deleted'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/assignment_submission/<int:submission_id>/comment', methods=['POST'])
@login_required
@role_required('teacher')
def add_assignment_comment(submission_id):
    """Add a comment to an assignment submission"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        data = request.get_json()
        comment_text = data.get('comment_text', '').strip()
        
        if not comment_text:
            return jsonify({'success': False, 'message': 'Comment text is required'}), 400
        
        # Verify the submission belongs to this teacher's assignment
        submission = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            AssignmentSubmission.id == submission_id,
            Assignment.teacher_id == teacher_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'Submission not found'}), 404
        
        # Create the comment
        comment = AssignmentComment(
            submission_id=submission_id,
            teacher_id=teacher_id,
            comment_text=comment_text
        )
        
        db.session.add(comment)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Comment added successfully',
            'comment': {
                'id': comment.id,
                'comment_text': comment.comment_text,
                'created_at': comment.created_at.strftime('%Y-%m-%d %H:%M:%S')
            }
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/verify_assignment/<int:submission_id>', methods=['POST'])
@login_required
@role_required('teacher')
def verify_assignment_submission(submission_id):
    """Verify an assignment submission"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Verify the submission belongs to this teacher's assignment
        submission = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            AssignmentSubmission.id == submission_id,
            Assignment.teacher_id == teacher_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'Submission not found'}), 404
        
        # Check if already verified
        if submission.is_verified:
            return jsonify({'success': False, 'message': 'Assignment is already verified'}), 400
        
        # Update verification status
        submission.is_verified = True
        submission.verified_at = datetime.now()
        submission.verified_by = teacher_id
        assignment = submission.assignment
        message = f"Assignment Verified: {assignment.title}"
        n = StudentNotification(
            student_id=submission.student_id,
            course_assignment_id=assignment.course_assignment_id,
            message=message,
            is_read=False
        )
        db.session.add(n)
        
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Assignment verified successfully',
            'verified_at': submission.verified_at.strftime('%Y-%m-%d %H:%M:%S')
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/auto_grade_assignments', methods=['POST'])
@login_required
@role_required('teacher')
def auto_grade_assignments():
    """Auto grade assignment submissions using Gemini 2.5 Pro"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        data = request.get_json()
        submission_ids = data.get('submission_ids', [])
        
        if not submission_ids:
            return jsonify({'success': False, 'message': 'No submissions selected for auto grading'}), 400
        
        graded_count = 0
        failed_count = 0
        
        for submission_id in submission_ids:
            try:
                # Get submission with assignment details
                submission = db.session.query(AssignmentSubmission).join(
                    Assignment, AssignmentSubmission.assignment_id == Assignment.id
                ).filter(
                    AssignmentSubmission.id == submission_id,
                    Assignment.teacher_id == teacher_id
                ).first()
                
                if not submission:
                    failed_count += 1
                    continue
                
                # Skip if already auto graded
                if submission.is_auto_graded:
                    continue
                
                # Extract text from submitted file
                submission_text = extract_text_from_file(submission.file_path, submission.original_filename)
                if not submission_text or submission_text.startswith('ERROR'):
                    failed_count += 1
                    continue
                
                # Get assignment content and details
                assignment = submission.assignment
                assignment_questions = assignment.content
                total_marks = assignment.marks
                
                # Create grading prompt for Gemini 2.5 Pro
                grading_prompt = f"""
You are an expert academic grader. Please grade the following assignment submission carefully and provide detailed feedback.

ASSIGNMENT DETAILS:
Title: {assignment.title}
Total Marks: {total_marks}
Course: {assignment.course_name}

ASSIGNMENT QUESTIONS/REQUIREMENTS:
{assignment_questions}

STUDENT SUBMISSION:
{submission_text}

GRADING INSTRUCTIONS:
1. Evaluate the submission against the assignment requirements
2. Assess content quality, accuracy, completeness, and presentation
3. Provide a numerical score out of {total_marks} marks
4. Give detailed feedback explaining the grade
5. Highlight strengths and areas for improvement
6. Be fair and constructive in your evaluation

Please respond in the following JSON format:
{{
    "score": <numerical_score_out_of_{total_marks}>,
    "feedback": "<detailed_feedback_explaining_the_grade>",
    "strengths": "<what_the_student_did_well>",
    "improvements": "<areas_for_improvement>"
}}

                        Ensure your response is valid JSON and the score is a number between 0 and {total_marks}.
"""
                
                # Use Gemini 2.5 Pro for grading
                gemini_response = ask_gemini(grading_prompt, model="gemini-2.5-pro")
                
                if gemini_response.startswith('ERROR'):
                    failed_count += 1
                    continue
                
                # Parse the JSON response
                try:
                    # Clean the response to extract JSON
                    json_start = gemini_response.find('{')
                    json_end = gemini_response.rfind('}') + 1
                    if json_start != -1 and json_end != -1:
                        json_response = gemini_response[json_start:json_end]
                        grading_result = json.loads(json_response)
                    else:
                        # Fallback parsing if JSON markers not found
                        grading_result = json.loads(gemini_response)
                    
                    score = float(grading_result.get('score', 0))
                    feedback = grading_result.get('feedback', 'Auto grading completed')
                    strengths = grading_result.get('strengths', '')
                    improvements = grading_result.get('improvements', '')
                    
                    # Combine feedback
                    full_feedback = f"**FEEDBACK:** {feedback}\n\n**STRENGTHS:** {strengths}\n\n**AREAS FOR IMPROVEMENT:** {improvements}"
                    
                    # Ensure score is within valid range
                    score = max(0, min(score, total_marks))
                    
                except (json.JSONDecodeError, KeyError, ValueError):
                    # Fallback if JSON parsing fails
                    score = total_marks * 0.7  # Give 70% as default
                    full_feedback = f"Auto grading completed. Response: {gemini_response[:500]}..."
                
                # Update submission with auto grading results
                submission.is_auto_graded = True
                submission.auto_grade_score = score
                submission.auto_grade_feedback = full_feedback
                submission.auto_graded_at = datetime.now()
                submission.auto_graded_by = teacher_id
                assignment = submission.assignment
                message = f"Assignment Auto-Graded: {assignment.title}"
                n = StudentNotification(
                    student_id=submission.student_id,
                    course_assignment_id=assignment.course_assignment_id,
                    message=message,
                    is_read=False
                )
                db.session.add(n)
                db.session.commit()
                
                graded_count += 1
                
            except Exception as e:
                print(f"Error grading submission {submission_id}: {str(e)}")
                failed_count += 1
                continue
        
        # Commit all changes
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Auto grading completed. {graded_count} assignments graded successfully.',
            'graded_count': graded_count,
            'failed_count': failed_count
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Auto grading failed: {str(e)}'}), 500

@app.route('/api/teacher/auto_graded_assignments')
@login_required
@role_required('teacher')
def get_auto_graded_assignments():
    """Get all auto graded assignments for the teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get all auto graded submissions for this teacher
        auto_graded_submissions = db.session.query(AssignmentSubmission).join(
            Assignment, AssignmentSubmission.assignment_id == Assignment.id
        ).filter(
            Assignment.teacher_id == teacher_id,
            AssignmentSubmission.is_auto_graded == True
        ).all()
        
        submissions_data = []
        for submission in auto_graded_submissions:
            # Get student info
            student = Student.query.get(submission.student_id)
            assignment = submission.assignment
            
            submissions_data.append({
                'id': submission.id,
                'assignment_id': assignment.id,
                'assignment_title': assignment.title,
                'student_name': student.name if student else 'Unknown',
                'student_roll_no': student.roll_no if student else 'Unknown',
                'session': assignment.session,
                'course_name': assignment.course_name,
                'original_filename': submission.original_filename,
                'submitted_at': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S'),
                'auto_grade_score': submission.auto_grade_score,
                'auto_grade_feedback': submission.auto_grade_feedback,
                'auto_graded_at': submission.auto_graded_at.strftime('%Y-%m-%d %H:%M:%S') if submission.auto_graded_at else None,
                'total_marks': assignment.marks
            })
        
        # Group by session
        grouped_submissions = {}
        for submission in submissions_data:
            session = submission['session']
            if session not in grouped_submissions:
                grouped_submissions[session] = []
            grouped_submissions[session].append(submission)
        
        return jsonify({
            'success': True,
            'submissions': grouped_submissions
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment/<int:assignment_id>/submit', methods=['POST'])
@login_required
@role_required('student')
def submit_assignment(assignment_id):
    """Submit an assignment file"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Check if file was uploaded
        if 'submission_file' not in request.files:
            return jsonify({'success': False, 'message': 'No file uploaded'}), 400
        
        file = request.files['submission_file']
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        # Verify the assignment exists and is shared
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            shared_with_students=True
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found or not shared'}), 404
        
        # Check if the due date has passed
        current_time = datetime.now()
        if current_time > assignment.due_date:
            return jsonify({'success': False, 'message': 'You cannot submit because the due date has passed.'}), 400
        
        # Check if student already submitted this assignment
        existing_submission = AssignmentSubmission.query.filter_by(
            assignment_id=assignment_id,
            student_id=student_id
        ).first()
        
        if existing_submission:
            return jsonify({'success': False, 'message': 'You have already submitted this assignment'}), 400
        
        # Create submissions directory if it doesn't exist
        submissions_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'assignment_submissions')
        os.makedirs(submissions_dir, exist_ok=True)
        
        # Generate unique filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        original_filename = secure_filename(file.filename)
        filename = f"assignment_{assignment_id}_student_{student_id}_{timestamp}_{original_filename}"
        file_path = os.path.join(submissions_dir, filename)
        
        # Save the file
        file.save(file_path)
        
        # Get student comment from form data
        student_comment = request.form.get('submissionComments', '').strip()
        
        # Create submission record
        submission = AssignmentSubmission(
            assignment_id=assignment_id,
            student_id=student_id,
            filename=filename,
            original_filename=original_filename,
            file_path=file_path,
            student_comment=student_comment if student_comment else None
        )
        
        db.session.add(submission)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Assignment submitted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment/<int:assignment_id>/resubmit', methods=['POST'])
@login_required
@role_required('student')
def resubmit_assignment(assignment_id):
    """Resubmit an assignment file (for rejected submissions)"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Check if file was uploaded
        if 'submission_file' not in request.files:
            return jsonify({'success': False, 'message': 'No file uploaded'}), 400
        
        file = request.files['submission_file']
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        # Verify the assignment exists and is shared
        assignment = Assignment.query.filter_by(
            id=assignment_id,
            shared_with_students=True
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found or not shared'}), 404
        
        # Check if the due date has passed
        current_time = datetime.now()
        if current_time > assignment.due_date:
            return jsonify({'success': False, 'message': 'You cannot submit because the due date has passed.'}), 400
        
        # Check if student has an existing submission
        existing_submission = AssignmentSubmission.query.filter_by(
            assignment_id=assignment_id,
            student_id=student_id
        ).first()
        
        if not existing_submission:
            return jsonify({'success': False, 'message': 'No previous submission found to resubmit'}), 400
        
        # Create submissions directory if it doesn't exist
        submissions_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'assignment_submissions')
        os.makedirs(submissions_dir, exist_ok=True)
        
        # Remove old file if it exists
        if existing_submission.file_path and os.path.exists(existing_submission.file_path):
            try:
                os.remove(existing_submission.file_path)
            except OSError:
                pass  # Continue even if file deletion fails
        
        # Generate unique filename for resubmission
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        original_filename = secure_filename(file.filename)
        filename = f"assignment_{assignment_id}_student_{student_id}_resubmit_{timestamp}_{original_filename}"
        file_path = os.path.join(submissions_dir, filename)
        
        # Save the new file
        file.save(file_path)
        
        # Get student comment from form data
        student_comment = request.form.get('submissionComments', '').strip()
        
        # Update existing submission record
        existing_submission.filename = filename
        existing_submission.original_filename = original_filename
        existing_submission.file_path = file_path
        existing_submission.student_comment = student_comment if student_comment else None
        existing_submission.submitted_at = datetime.utcnow()
        
        # Clear previous teacher comments for the resubmission
        AssignmentComment.query.filter_by(submission_id=existing_submission.id).delete()
        
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Assignment resubmitted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_submissions')
@login_required
@role_required('student')
def get_student_assignment_submissions():
    """Get all assignment submissions for the current student with comments"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Get all submissions by this student
        submissions = AssignmentSubmission.query.filter_by(student_id=student_id).all()
        
        submissions_data = []
        for submission in submissions:
            assignment = Assignment.query.get(submission.assignment_id)
            
            # Get comments for this submission
            comments = AssignmentComment.query.filter_by(submission_id=submission.id).all()
            comments_data = [{
                'id': comment.id,
                'comment_text': comment.comment_text,
                'created_at': comment.created_at.strftime('%Y-%m-%d %H:%M:%S')
            } for comment in comments]
            
            submissions_data.append({
                'id': submission.id,
                'assignment_id': assignment.id,
                'assignment_title': assignment.title,
                'course_name': assignment.course_name,
                'session': assignment.session,
                'original_filename': submission.original_filename,
                'submitted_at': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S'),
                'comments': comments_data
            })
        
        return jsonify({
            'success': True,
            'submissions': submissions_data
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/shared_assignments')
@login_required
@role_required('student')
def get_student_shared_assignments():
    """Get all shared assignments for the current student"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        if not course_ids:
            shared_assignments = []
        else:
            shared_assignments = Assignment.query.filter(
                Assignment.shared_with_students.is_(True),
                Assignment.course_assignment_id.in_(course_ids)
            ).all()
        
        assignments_data = []
        for assignment in shared_assignments:
            # Check if student has already submitted this assignment
            submission = AssignmentSubmission.query.filter_by(
                assignment_id=assignment.id,
                student_id=student_id
            ).first()
            
            assignments_data.append({
                'id': assignment.id,
                'title': assignment.title,
                'course_name': assignment.course_name,
                'session': assignment.session,
                'created_at': assignment.created_at.strftime('%Y-%m-%d %H:%M:%S'),
                'has_submitted': submission is not None,
                'submission_date': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S') if submission else None
            })
        
        # Group by session
        grouped_assignments = {}
        for assignment in assignments_data:
            session = assignment['session']
            if session not in grouped_assignments:
                grouped_assignments[session] = []
            grouped_assignments[session].append(assignment)
        
        return jsonify({
            'success': True,
            'assignments': grouped_assignments
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

def parse_and_save_questions(quiz_id, quiz_content, quiz_type):
    """Parse quiz content and save individual questions to the database"""
    from models import Question

    try:
        lines = [l.strip() for l in (quiz_content or '').split('\n')]
        current_question = ''
        current_options = {}
        current_answer = None
        points = 1
        detected_type = None

        def extract_marks(text):
            m = re.search(r'(?i)(?:\[\s*marks\s*[:\-]\s*(\d+)\s*\]|\(\s*(\d+)\s*marks?\s*\)|\bmarks\s*[:\-]\s*(\d+)\b|\[(\d+)\s*marks?\])', text)
            if m:
                for g in m.groups():
                    if g:
                        try:
                            return int(g)
                        except:
                            pass
            return None

        def flush_question():
            nonlocal current_question, current_options, current_answer, points, detected_type
            if current_question:
                q_type = detected_type if detected_type else 'theoretical'
                save_question(quiz_id, current_question, current_options, current_answer, q_type, points)
            current_question = ''
            current_options = {}
            current_answer = None
            points = 1
            detected_type = None

        header_pattern = re.compile(r'(?is)^(?:question\s*#?\s*\d+|q\s*#?\s*\d+|\d+)\s*(?:[:\.\-–—]|::)?\s*(.*)$')

        for line in lines:
            if not line:
                continue

            # Clean markdown/bullet prefixes
            line = re.sub(r'^\s*[*•\-]+\s*', '', line)
            line = re.sub(r'\*\*(.*?)\*\*', r'\1', line)
            line = re.sub(r'\*(.*?)\*', r'\1', line)

            if header_pattern.match(line):
                flush_question()
                current_question = line
                mk = extract_marks(line)
                points = mk if mk is not None else 1
                continue

            om = re.match(r'(?i)^\s*([-*•]\s*)?([A-D])\s*[\)\.\-–—]\s*(.+)$', line)
            if om and current_question:
                letter = om.group(2).lower()
                text = om.group(3).strip()
                current_options[f'option_{letter}'] = text
                if len(current_options) >= 2:
                    detected_type = 'mcq'
                continue

            if current_question and re.search(r'(?i)\b(correct\s*answer|answer)\s*[:\-]', line):
                am = re.search(r'(?i)\b([A-D])\b', line)
                if am:
                    current_answer = am.group(1).lower()
                else:
                    txt = re.sub(r'(?i)\b(correct\s*answer|answer)\s*[:\-]\s*', '', line).strip()
                    for k in ['option_a', 'option_b', 'option_c', 'option_d']:
                        if current_options.get(k) and current_options.get(k).strip().lower() == txt.lower():
                            current_answer = k[-1]
                            break
                continue

            if current_question and re.search(r'(?i)\bmarks\b|\bpoints\b', line):
                mk = extract_marks(line)
                if mk is not None:
                    points = mk
                else:
                    nm = re.search(r'(\d+)', line)
                    if nm:
                        points = int(nm.group(1))
                continue

            if current_question:
                current_question = current_question + '\n' + line

        flush_question()

    except Exception as e:
        print(f"Error parsing quiz content: {str(e)}")
        raise e

def save_question(quiz_id, question_text, options, correct_answer, question_type, points):
    """Save a single question to the database"""
    from models import Question

    try:
        # Normalize header prefixes and remove marks annotations from question text
        qt = question_text or ''
        qt = re.sub(r'(?is)^\s*(?:question\s*#?\s*\d+|q\s*#?\s*\d+|\d+)\s*(?:[:\.\-–—]|::)?\s*', '', qt)
        qt = re.sub(r'(?is)\[\s*marks\s*[:\-]\s*\d+\s*\]|\(\s*\d+\s*marks?\s*\)|\bmarks\s*[:\-]\s*\d+\b|\[(\d+)\s*marks?\]', '', qt)
        qt = re.sub(r'\s+', ' ', qt).strip()

        # Ensure correct_answer letter normalization
        ca = None
        if question_type == 'mcq' and correct_answer:
            ca = str(correct_answer).strip().lower()
            if ca in ['a', 'b', 'c', 'd']:
                ca = ca
            else:
                # Try to map by matching option text
                for k in ['option_a', 'option_b', 'option_c', 'option_d']:
                    if options.get(k) and options.get(k).strip().lower() == ca.lower():
                        ca = k[-1]
                        break
                # Fallback: unset if not letter
                if ca not in ['a', 'b', 'c', 'd']:
                    ca = None

        question = Question(
            quiz_id=quiz_id,
            question_text=qt,
            question_type=question_type,
            points=points or 1,
            option_a=options.get('option_a'),
            option_b=options.get('option_b'),
            option_c=options.get('option_c'),
            option_d=options.get('option_d'),
            correct_answer=ca.upper() if ca else None
        )

        db.session.add(question)
        db.session.commit()

    except Exception as e:
        print(f"Error saving question: {str(e)}")
        db.session.rollback()
        raise e

@app.route('/api/generate_quiz', methods=['POST'])
@login_required
@role_required('teacher')
def generate_quiz():
    """Generate quiz using ChatGPT API"""
    try:
        data = request.get_json()
        
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Validate required fields
        required_fields = ['title', 'course_assignment_id', 'document_ids', 'questions_count', 'marks', 'due_date', 'quiz_type']
        for field in required_fields:
            if field not in data:
                return jsonify({'success': False, 'message': f'Missing required field: {field}'}), 400
        
        # Verify course belongs to teacher
        course = CourseAssignment.query.filter_by(
            id=data['course_assignment_id'],
            teacher_id=teacher_id
        ).first()
        
        if not course:
            return jsonify({'success': False, 'message': 'Course not found'}), 404
        
        # Get documents content
        document_ids = data['document_ids']
        documents = Document.query.filter(
            Document.id.in_(document_ids),
            Document.teacher_id == teacher_id
        ).all()
        
        if not documents:
            return jsonify({'success': False, 'message': 'No documents found'}), 404
        
        # Combine document content
        combined_content = ""
        for doc in documents:
            combined_content += f"\n\n--- {doc.title or doc.original_filename} ---\n"
            combined_content += doc.content or ""
        
        # Get custom instructions if provided
        custom_instructions = data.get('custom_instructions', '').strip()
        
        # Get quiz type first
        quiz_type = data['quiz_type']
        questions_count = data['questions_count']
        
        # Function to distribute marks intelligently based on question importance
        def distribute_marks_intelligently(total_marks, num_questions):
            """
            Distribute marks among questions with higher marks for important questions
            """
            if num_questions == 0:
                return []
            
            # Calculate base marks per question
            base_marks = total_marks // num_questions
            remaining_marks = total_marks % num_questions
            
            # Create marks distribution array
            marks_distribution = [base_marks] * num_questions
            
            # Distribute remaining marks to first few questions (considered more important)
            for i in range(remaining_marks):
                marks_distribution[i] += 1
            
            # Apply importance weighting - give more marks to first questions
            # Redistribute to make important questions have higher marks
            if num_questions > 1 and total_marks > num_questions:
                # Calculate importance weights (higher for earlier questions)
                weights = []
                for i in range(num_questions):
                    # First question gets highest weight, decreasing for subsequent questions
                    weight = num_questions - i
                    weights.append(weight)
                
                total_weight = sum(weights)
                
                # Redistribute marks based on weights
                new_distribution = []
                allocated_marks = 0
                
                for i in range(num_questions - 1):
                    # Calculate marks for this question based on weight
                    question_marks = max(1, int((weights[i] / total_weight) * total_marks))
                    new_distribution.append(question_marks)
                    allocated_marks += question_marks
                
                # Last question gets remaining marks (at least 1)
                last_question_marks = max(1, total_marks - allocated_marks)
                new_distribution.append(last_question_marks)
                
                # Ensure total is correct
                current_total = sum(new_distribution)
                if current_total != total_marks:
                    # Adjust the first question to match total
                    new_distribution[0] += (total_marks - current_total)
                    if new_distribution[0] < 1:
                        new_distribution[0] = 1
                        # Redistribute from other questions
                        excess = 1 - new_distribution[0]
                        for i in range(1, len(new_distribution)):
                            if new_distribution[i] > 1 and excess > 0:
                                reduction = min(new_distribution[i] - 1, excess)
                                new_distribution[i] -= reduction
                                excess -= reduction
                                if excess == 0:
                                    break
                
                marks_distribution = new_distribution
            
            return marks_distribution

        # Get intelligent marks distribution
        marks_per_question = distribute_marks_intelligently(int(data['marks']), questions_count)
        
        # Create marks instruction for the prompt
        marks_instruction = "MARKS DISTRIBUTION (assign exactly these marks to each question in order):\n"
        for i, marks in enumerate(marks_per_question, 1):
            marks_instruction += f"Question {i}: {marks} marks\n"
        
        # Parse custom instructions for MCQs + Theoretical distribution
        mcq_count = 0
        theoretical_count = 0
        distribution_guidance = ""
        
        if quiz_type == 'mixed' and custom_instructions:
            # Try to extract question distribution from custom instructions
            import re
            
            # Look for patterns like "5 MCQs and 3 theoretical", "2 mcq 1 theory", etc.
            mcq_patterns = [
                r'(\d+)\s*mcqs?\s*(?:and|,)?\s*(\d+)\s*(?:theoretical?|theory)',
                r'(\d+)\s*(?:multiple\s*choice|mc)\s*(?:and|,)?\s*(\d+)\s*(?:theoretical?|theory|descriptive)',
                r'(\d+)\s*mcqs?\s*(?:questions?)?\s*(?:and|,)?\s*(\d+)\s*(?:theoretical?|theory|descriptive)',
            ]
            
            for pattern in mcq_patterns:
                match = re.search(pattern, custom_instructions.lower())
                if match:
                    mcq_count = int(match.group(1))
                    theoretical_count = int(match.group(2))
                    break
            
            # If no specific distribution found, try to find just MCQ count
            if mcq_count == 0 and theoretical_count == 0:
                mcq_only_patterns = [
                    r'(\d+)\s*mcqs?',
                    r'(\d+)\s*multiple\s*choice',
                ]
                
                for pattern in mcq_only_patterns:
                    match = re.search(pattern, custom_instructions.lower())
                    if match:
                        mcq_count = int(match.group(1))
                        theoretical_count = questions_count - mcq_count
                        break
            
            # If still no distribution found, use default split
            if mcq_count == 0 and theoretical_count == 0:
                mcq_count = max(1, questions_count // 2)
                theoretical_count = questions_count - mcq_count
                distribution_guidance = f"Since no specific distribution was mentioned, create {mcq_count} MCQs and {theoretical_count} theoretical questions."
            else:
                distribution_guidance = f"Create exactly {mcq_count} MCQs and {theoretical_count} theoretical questions as specified."
            
            # Validate the distribution
            if mcq_count + theoretical_count != questions_count:
                # Adjust to match total questions
                if mcq_count + theoretical_count > questions_count:
                    # Reduce theoretical questions first
                    excess = (mcq_count + theoretical_count) - questions_count
                    theoretical_count = max(0, theoretical_count - excess)
                    mcq_count = questions_count - theoretical_count
                else:
                    # Add to theoretical questions
                    shortage = questions_count - (mcq_count + theoretical_count)
                    theoretical_count += shortage
                
                distribution_guidance = f"Adjusted distribution: Create exactly {mcq_count} MCQs and {theoretical_count} theoretical questions to match the total of {questions_count} questions."
        
        # Build the user prompt based on quiz type
        
        # Create a professional quiz generation prompt that focuses ONLY on the provided document content
        if quiz_type == 'mcq':
            # Create format examples with actual marks
            format_examples = ""
            for i, marks in enumerate(marks_per_question, 1):
                if i <= 2:  # Show first 2 examples
                    format_examples += f"""
Question {i}: [Question text based on document content] [Marks: {marks:02d}]
A) [1-4 words option - derived from document content]
B) [1-4 words option - derived from document content] 
C) [1-4 words option - derived from document content]
D) [1-4 words option - derived from document content]
Correct Answer: [A/B/C/D]
"""
            if questions_count > 2:
                format_examples += "[Continue same format for remaining questions...]"
            
            format_instruction = f"""
FORMAT REQUIREMENTS FOR MCQs:
- Create exactly {questions_count} multiple choice questions
- Each question must have exactly 4 options labeled A, B, C, D
- CRITICAL: All 4 options (1 correct + 3 incorrect) must be derived from the document content
- OPTION LENGTH REQUIREMENT: Each option must be 1-4 words maximum - keep options short and concise
- The correct answer must be factually accurate based on the document
- The 3 incorrect options must be plausible but wrong, also based on information or concepts from the document
- Do NOT create fictional or external options - all options must relate to content in the document
- Clearly indicate the correct answer for each question
- Use professional academic language
- Number each question (1, 2, 3, etc.)
- MARKS DISPLAY: Add marks in bold brackets after each question number using the exact marks specified in the distribution
- Format as follows:
{format_examples}

CRITICAL REQUIREMENTS:
- Each MCQ option must be 1-4 words maximum
- All options must be realistic and based on the document content
- Incorrect options should be believable alternatives that someone might confuse with the correct answer
- All options must be grounded in the document's subject matter
- Use the EXACT marks specified in the marks distribution for each question
"""
        elif quiz_type == 'theoretical':
            # Create format examples with actual marks
            format_examples = ""
            for i, marks in enumerate(marks_per_question, 1):
                if i <= 2:  # Show first 2 examples
                    format_examples += f"""
Question {i}: [Detailed question requiring explanation] [Marks: {marks:02d}]
"""
            if questions_count > 2:
                format_examples += "[Continue same format for remaining questions...]"
            
            format_instruction = f"""
FORMAT REQUIREMENTS FOR THEORETICAL QUESTIONS:
- Create exactly {questions_count} descriptive/theoretical questions
- Questions should require detailed explanations based on the document content
- Use professional academic language
- Number each question (1, 2, 3, etc.)
- MARKS DISPLAY: Add marks in bold brackets after each question number using the exact marks specified in the distribution
- Format as follows:
{format_examples}

IMPORTANT: Use the EXACT marks specified in the marks distribution for each question
"""
        else:  # MCQs + Theoretical
            # Use parsed distribution or default split
            if mcq_count == 0 and theoretical_count == 0:
                mcq_count = max(1, questions_count // 2)
                theoretical_count = questions_count - mcq_count
                distribution_guidance = f"Create {mcq_count} MCQs and {theoretical_count} theoretical questions (default distribution)."
            
            # Create format examples with actual marks for mixed quiz
            mcq_examples = ""
            theoretical_examples = ""
            
            # Show examples for MCQ questions
            mcq_example_count = 0
            for i, marks in enumerate(marks_per_question, 1):
                if mcq_example_count < mcq_count and mcq_example_count < 1:  # Show 1 MCQ example
                    mcq_examples += f"""
Question {i}: [Question text based on document content] [Marks: {marks:02d}]
A) [1-4 words option - derived from document content]
B) [1-4 words option - derived from document content] 
C) [1-4 words option - derived from document content]
D) [1-4 words option - derived from document content]
Correct Answer: [A/B/C/D]
"""
                    mcq_example_count += 1
            
            # Show examples for theoretical questions
            theoretical_example_count = 0
            for i, marks in enumerate(marks_per_question[mcq_count:], mcq_count + 1):
                if theoretical_example_count < theoretical_count and theoretical_example_count < 1:  # Show 1 theoretical example
                    theoretical_examples += f"""
Question {i}: [Detailed question requiring explanation based on document content] [Marks: {marks:02d}]
"""
                    theoretical_example_count += 1
            
            format_instruction = f"""
FORMAT REQUIREMENTS FOR MIXED QUIZ (MCQs + Theoretical):
- Create exactly {questions_count} questions total
- DISTRIBUTION: {distribution_guidance}
- Create {mcq_count} MCQ questions followed by {theoretical_count} theoretical questions
- For MCQ questions: Each must have exactly 4 options labeled A, B, C, D with correct answer indicated
- OPTION LENGTH REQUIREMENT: Each MCQ option must be 1-4 words maximum - keep options short and concise
- For Theoretical questions: Create descriptive questions requiring detailed explanations
- CRITICAL: All questions and options must be derived from the document content only
- Use professional academic language
- Number each question sequentially (1, 2, 3, etc.)
- MARKS DISPLAY: Add marks in bold brackets after each question number using the exact marks specified in the distribution
- Format as follows:

MCQ Example:
{mcq_examples}
Theoretical Example:
{theoretical_examples}
[Continue same format for remaining questions...]

CRITICAL REQUIREMENTS:
- Each MCQ option must be 1-4 words maximum
- You must create exactly {mcq_count} MCQ questions and exactly {theoretical_count} theoretical questions
- Use the EXACT marks specified in the marks distribution for each question
- Do not deviate from the specified distribution
"""
        


        # Generate intelligent auto-instructions when custom instructions are empty
        if not custom_instructions:
            # Create intelligent auto-generation instructions based on quiz parameters
            auto_instructions = f"""AUTO-GENERATION MODE: Create a balanced and comprehensive quiz with the following specifications:

QUIZ PARAMETERS:
- Type: {quiz_type.replace('_', ' ').title()}
- Questions: {questions_count}
- Total Marks: {data['marks']}
- Documents: {len(documents)} document(s) uploaded

{marks_instruction}

INTELLIGENT GENERATION GUIDELINES:
1. Distribute questions evenly across all major topics covered in the document(s)
2. Ensure a good mix of difficulty levels (30% easy, 50% medium, 20% challenging)
3. Focus on key concepts, important facts, and critical understanding points
4. For MCQs: Create realistic distractors that test genuine understanding
5. For Theoretical: Ask questions that require explanation, analysis, or application
6. Maintain academic rigor while ensuring questions are fair and answerable
7. Cover both factual knowledge and conceptual understanding
8. Ensure questions test different cognitive levels (recall, comprehension, application, analysis)
9. IMPORTANT: Assign marks to each question exactly as specified in the marks distribution above

CONTENT FOCUS AREAS:
- Main concepts and definitions
- Important processes or procedures
- Key relationships and connections
- Practical applications
- Critical analysis points
- Significant examples or case studies

This auto-generated quiz will provide a comprehensive assessment of the document content without requiring specific teacher instructions."""
            
            effective_instructions = auto_instructions
        else:
            effective_instructions = custom_instructions + f"\n\n{marks_instruction}"

        # Create the comprehensive prompt
        user_prompt = f"""QUIZ TITLE: {data['title']}
COURSE: {course.course_name}
TOTAL MARKS: {data['marks']}

STRICT INSTRUCTIONS:
1. Base ALL questions EXCLUSIVELY on the provided document content below
2. Do NOT use any external knowledge or information not present in the documents
3. Do NOT make assumptions beyond what is explicitly stated in the documents
4. Create questions that test understanding of the specific content provided
5. Ensure all questions can be answered using ONLY the information from the documents
6. FOR MCQs: ALL 4 OPTIONS (1 correct + 3 incorrect) must be derived from the document content - no external or fictional options allowed

{format_instruction}

DOCUMENT CONTENT TO BASE QUIZ ON:
{combined_content}

TEACHER'S SPECIFIC INSTRUCTIONS:
{effective_instructions}

CRITICAL REMINDER FOR MCQs: When creating multiple choice questions, ensure that:
- The correct answer is factually accurate based on the document
- All 3 incorrect options are plausible but wrong alternatives that are also based on information or concepts from the document
- No option should be completely fictional or from external knowledge
- All options should be realistic choices that relate to the document's content

IMPORTANT REMINDER: Generate questions based ONLY on the content provided in the documents above. Do not include any external knowledge or information not present in the source material."""
        
        # Generate quiz using Gemini AI
        try:
            # Create the enhanced system prompt for professional quiz generation
            system_prompt = """You are an expert academic quiz generator specializing in creating high-quality educational assessments. Your expertise includes:

CORE PRINCIPLES:
1. Generate questions based EXCLUSIVELY on the provided document content
2. Never use external knowledge or information not present in the documents
3. Create clear, unambiguous questions with professional academic formatting
4. Follow the exact format requirements specified with precision
5. Ensure all questions are answerable using only the provided material
6. Maintain academic rigor while ensuring accessibility

FOR MCQ QUESTIONS:
- The correct answer must be directly and explicitly supported by the document content
- All 3 incorrect options must be plausible alternatives derived from information or concepts within the document
- Incorrect options should be believable distractors that test understanding, not random choices
- No option should be invented, fictional, or from external knowledge
- All options should be realistic and directly relate to the document's subject matter
- Avoid obvious incorrect answers that make the question too easy

FOR THEORETICAL QUESTIONS:
- Create questions that require synthesis and analysis of document content
- Questions should test comprehension, application, and critical thinking
- Ensure questions can be answered comprehensively using only the provided material
- Frame questions to encourage detailed, well-structured responses

FOR MIXED QUIZZES (MCQs + Theoretical):
- Follow the exact distribution specified in custom instructions
- Maintain consistent difficulty level across both question types
- Ensure smooth transition between question formats
- Balance coverage of different topics from the document content

QUALITY STANDARDS:
- Use professional academic language appropriate for the educational level
- Ensure questions are neither too easy nor impossibly difficult
- Test understanding rather than mere memorization
- Create questions that assess different cognitive levels (knowledge, comprehension, application, analysis)

You must strictly adhere to these guidelines and the specific formatting requirements provided."""
            
            # Combine system and user prompts
            full_prompt = f"{system_prompt}\n\n{user_prompt}"
            
            # Generate content using Gemini 2.5 Pro via centralized client for enhanced quality
            quiz_content = ask_gemini(full_prompt)
            
            # Check if there was an error in the response
            if quiz_content.startswith("ERROR contacting Gemini:"):
                return jsonify({'success': False, 'message': f'Error generating quiz: {quiz_content}'}), 500
            
        except Exception as gemini_error:
            return jsonify({'success': False, 'message': f'Error generating quiz: {str(gemini_error)}'}), 500
        
        # Parse due date
        due_date = datetime.fromisoformat(data['due_date'].replace('Z', '+00:00'))
        
        # Create quiz record
        quiz = Quiz(
            title=data['title'],
            content=quiz_content,
            document_ids=json.dumps(document_ids),
            course_assignment_id=data['course_assignment_id'],
            session=course.session,
            course_name=course.course_name,
            questions_count=int(questions_count),
            marks=int(data['marks']),
            due_date=due_date,
            custom_instructions=custom_instructions,
            quiz_type=quiz_type,
            shared_with_students=False,
            created_by=teacher_id,
            teacher_id=teacher_id
        )
        
        db.session.add(quiz)
        db.session.commit()
        
        # Parse and save individual questions for mixed quiz types
        try:
            parse_and_save_questions(quiz.id, quiz_content, quiz_type)
        except Exception as parse_error:
            print(f"Warning: Could not parse questions for quiz {quiz.id}: {str(parse_error)}")
        
        return jsonify({
            'success': True,
            'message': 'Quiz generated successfully!',
            'quiz_id': quiz.id
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/teacher/quizzes')
@login_required
@role_required('teacher')
def get_teacher_quizzes():
    """Get all quizzes created by the current teacher, grouped by session with pagination"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get pagination parameters
        page = request.args.get('page', 1, type=int)
        per_page = request.args.get('per_page', 10, type=int)  # Default 10 quizzes per page
        limit_recent = request.args.get('limit_recent', 'false').lower() == 'true'
        
        # Base query
        query = Quiz.query.filter_by(created_by=teacher_id)
        
        # If limiting to recent quizzes, only show last 30 days
        if limit_recent:
            thirty_days_ago = datetime.now() - timedelta(days=30)
            query = query.filter(Quiz.created_at >= thirty_days_ago)
        
        # Order by session and creation date
        query = query.order_by(Quiz.session.desc(), Quiz.created_at.desc())
        
        # Apply pagination
        paginated_quizzes = query.paginate(
            page=page, 
            per_page=per_page, 
            error_out=False
        )
        
        # Group quizzes by session
        quizzes_by_session = {}
        for quiz in paginated_quizzes.items:
            session = quiz.session or 'No Session'
            if session not in quizzes_by_session:
                quizzes_by_session[session] = []
            
            quizzes_by_session[session].append({
                'id': quiz.id,
                'title': quiz.title,
                'course_name': quiz.course_name,
                'session': quiz.session,
                'questions_count': quiz.questions_count,
                'marks': quiz.marks,
                'quiz_type': quiz.quiz_type,
                'due_date': quiz.due_date.isoformat() if quiz.due_date else None,
                'shared_with_students': quiz.shared_with_students,
                'created_at': quiz.created_at.isoformat()
            })
        
        return jsonify({
            'success': True,
            'quizzes_by_session': quizzes_by_session,
            'pagination': {
                'page': paginated_quizzes.page,
                'pages': paginated_quizzes.pages,
                'per_page': paginated_quizzes.per_page,
                'total': paginated_quizzes.total,
                'has_next': paginated_quizzes.has_next,
                'has_prev': paginated_quizzes.has_prev
            }
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/toggle_share', methods=['POST'])
@login_required
@role_required('teacher')
def toggle_quiz_share(quiz_id):
    """Toggle quiz sharing with students"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        quiz = Quiz.query.filter_by(
            id=quiz_id,
            created_by=teacher_id
        ).first()
        
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404
        
        quiz.shared_with_students = not quiz.shared_with_students
        if not quiz.shared_with_students:
            setting = QuizAccessSetting.query.filter_by(quiz_id=quiz_id).first()
            if setting:
                db.session.delete(setting)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'shared': quiz.shared_with_students,
            'message': f'Quiz {"shared with" if quiz.shared_with_students else "hidden from"} students'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/share_with_time', methods=['POST'])
@login_required
@role_required('teacher')
def share_quiz_with_time(quiz_id):
    try:
        quiz = db.session.get(Quiz, quiz_id)
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        if quiz.teacher_id != teacher_id:
            return jsonify({'success': False, 'message': 'Unauthorized'}), 403

        data = request.get_json() or {}
        time_limit = data.get('time_limit_minutes')
        if not isinstance(time_limit, int) or time_limit <= 0 or time_limit > 360:
            return jsonify({'success': False, 'message': 'Invalid time limit'}), 400

        existing = QuizAccessSetting.query.filter_by(quiz_id=quiz_id).first()
        if existing:
            existing.time_limit_minutes = time_limit
            existing.shared_at = datetime.utcnow()
        else:
            setting = QuizAccessSetting(quiz_id=quiz_id, time_limit_minutes=time_limit)
            db.session.add(setting)

        quiz.shared_with_students = True
        try:
            recipients = []
            if quiz.course_assignment_id:
                enrollments = CourseStudentAssignment.query.filter_by(course_assignment_id=quiz.course_assignment_id).all()
                recipients = [e.student_id for e in enrollments]
            else:
                teacher = db.session.get(Teacher, quiz.teacher_id) if quiz.teacher_id else None
                if quiz.session and teacher and teacher.superuser_id:
                    students = Student.query.filter_by(session=quiz.session, superuser_id=teacher.superuser_id, is_verified=True).all()
                    recipients = [s.id for s in students]
            if recipients:
                msg = f'<span class="text-dark"><strong>{quiz.title or "Quiz"}</strong></span><br><small class="text-danger"><i class="fas fa-info-circle me-1"></i>Must Read Instructions</small>'
                for sid in recipients:
                    n = StudentNotification(student_id=sid, course_assignment_id=quiz.course_assignment_id, message=msg, is_read=False)
                    db.session.add(n)
        except Exception:
            db.session.rollback()
            pass
        db.session.commit()

        return jsonify({'success': True, 'message': 'Quiz shared with students', 'shared': True, 'time_limit_minutes': time_limit})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/reparse_questions', methods=['POST'])
@login_required
@role_required('teacher')
def reparse_quiz_questions(quiz_id):
    """Reparse a quiz's content and repopulate Question records (teacher-only)."""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)

        quiz = Quiz.query.filter_by(id=quiz_id, created_by=teacher_id).first()
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404

        # Remove existing questions
        Question.query.filter_by(quiz_id=quiz.id).delete()
        db.session.commit()

        # Reparse and save
        parse_and_save_questions(quiz.id, quiz.content or '', quiz.quiz_type or 'mcq')

        count = Question.query.filter_by(quiz_id=quiz.id).count()
        return jsonify({'success': True, 'message': 'Questions reparsed', 'count': count})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/download')
@login_required
@role_required('teacher')
def download_quiz_pdf(quiz_id):
    """Download quiz as PDF"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        quiz = Quiz.query.filter_by(
            id=quiz_id,
            created_by=teacher_id
        ).first()
        
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=50, bottomMargin=50, leftMargin=50, rightMargin=50)
        styles = getSampleStyleSheet()
        story = []
        
        # Enhanced header section with professional styling
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Title'],
            fontSize=20,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=15,
            textColor=colors.HexColor('#2d3748')
        )
        
        course_style = ParagraphStyle(
            'CourseStyle',
            parent=styles['Normal'],
            fontSize=14,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=10,
            textColor=colors.HexColor('#4a5568')
        )
        
        marks_style = ParagraphStyle(
            'MarksStyle',
            parent=styles['Normal'],
            fontSize=12,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=25,
            textColor=colors.HexColor('#e53e3e')
        )
        
        # Add professional header
        story.append(Paragraph(f"<b>{quiz.title}</b>", header_style))
        
        # Add course information if available
        course_info = getattr(quiz, 'course_name', None) or 'General'
        story.append(Paragraph(f"<b>COURSE: {course_info}</b>", course_style))
        
        # Add total marks if available
        total_marks = getattr(quiz, 'marks', None) or 'N/A'
        story.append(Paragraph(f"<b>TOTAL MARKS: {total_marks}</b>", marks_style))
        
        # Add a separator line
        from reportlab.platypus import HRFlowable
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor('#667eea')))
        story.append(Spacer(1, 20))
        
        # Process quiz content to remove unnecessary phrases, document content, and correct answers
        content_lines = quiz.content.split('\n')
        processed_content = []
        skip_document_section = False
        is_mcq_quiz = (getattr(quiz, 'quiz_type', 'mcq') or 'mcq').lower() in ['mcq', 'mixed']
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Check if we're entering a document content section
            if 'document content' in line.lower() and ('to base' in line.lower() or ':' in line):
                skip_document_section = True
                continue
            
            # Check if we're exiting document content section (usually when we see "TEACHER'S" or next section)
            if skip_document_section and ('teacher' in line.lower() or 'instructions:' in line.lower() or line.startswith('Question')):
                skip_document_section = False
            
            # Skip lines while in document content section
            if skip_document_section:
                continue
            
            # Skip correct answer/answer lines (robust for MCQs)
            if is_mcq_quiz:
                if (
                    line.lower().startswith('correct answer')
                    or 'correct answer' in line.lower()
                    or re.search(r'(?i)\banswer\s*[:\-–]\s*[A-D]\b', line)
                ):
                    continue
            
            # Skip unnecessary descriptive phrases and section headers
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
                'document content:',
                'teacher\'s specific instructions:'
            ]
            
            # Check if line contains any skip phrases
            should_skip = any(phrase in line.lower() for phrase in skip_phrases)
            
            if not should_skip:
                cleaned_line = line
                # Remove any inline answer markers from MCQ lines
                if is_mcq_quiz:
                    # Tail formats like "Correct Answer: B", "(Correct Answer: B)", "[Correct Answer: B]"
                    cleaned_line = re.sub(r'(?i)\b(correct\s*answer|answer)\s*[:\-–]?\s*[A-D]\b.*$', '', cleaned_line)
                    cleaned_line = re.sub(r'(?i)\s*\((?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\)\s*$', '', cleaned_line)
                    cleaned_line = re.sub(r'(?i)\s*\[(?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\]\s*$', '', cleaned_line)
                    cleaned_line = re.sub(r'(?i)\s*(?:-\s*correct\s*answer|—\s*correct\s*answer|\s*correct)\s*$', '', cleaned_line)
                # Remove markdown-like bold/italic
                cleaned_line = re.sub(r'\*\*(.*?)\*\*', r'\1', cleaned_line)
                cleaned_line = re.sub(r'\*([^*]+)\*', r'\1', cleaned_line)
                # Remove leftover asterisks used to mark correct options
                cleaned_line = re.sub(r'\*+', '', cleaned_line)
                cleaned_line = cleaned_line.strip()
                if cleaned_line:
                    processed_content.append(cleaned_line)
        
        # Enhanced question and option styling
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=13,
            fontName='Helvetica-Bold',
            spaceAfter=15,
            spaceBefore=10,
            leftIndent=0,
            textColor=colors.HexColor('#2d3748'),
            leading=18
        )
        
        option_style = ParagraphStyle(
            'OptionStyle',
            parent=styles['Normal'],
            fontSize=11,
            spaceAfter=8,
            leftIndent=25,
            textColor=colors.HexColor('#4a5568'),
            leading=16
        )
        
        # Style for question marks
        marks_highlight_style = ParagraphStyle(
            'MarksHighlightStyle',
            parent=styles['Normal'],
            fontSize=11,
            fontName='Helvetica-Bold',
            textColor=colors.HexColor('#e53e3e')
        )
        
        i = 0
        while i < len(processed_content):
            line = processed_content[i]
            if line:
                # Check if this is a question line
                if re.match(r'^(Question\s+\d+|Q\d+|\d+\.)', line, re.IGNORECASE):
                    # Enhanced formatting for question numbers and marks
                    formatted_line = re.sub(r'^(Question\s+\d+|Q\d+|\d+\.)', r'<font name="Helvetica-Bold" size="13" color="#2d3748">\1</font>', line, flags=re.IGNORECASE)
                    formatted_line = re.sub(r'(\[\d+\s*marks?\])', r'<font name="Helvetica-Bold" size="11" color="#e53e3e">\1</font>', formatted_line, flags=re.IGNORECASE)
                    formatted_line = re.sub(r'(\(\d+\s*marks?\))', r'<font name="Helvetica-Bold" size="11" color="#e53e3e">\1</font>', formatted_line, flags=re.IGNORECASE)
                    
                    story.append(Paragraph(formatted_line, question_style))
                    
                    # Check for MCQ options (A), B), C), D)) in the next lines
                    mcq_options = []
                    j = i + 1
                    while j < len(processed_content) and j < i + 5:  # Look ahead max 4 lines for options
                        next_line = processed_content[j].strip()
                        # Clean any inline correct answer marker appended to options
                        if is_mcq_quiz:
                            next_line = re.sub(r'(?i)\s*\((?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\)\s*$', '', next_line)
                            next_line = re.sub(r'(?i)\s*\[(?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\]\s*$', '', next_line)
                            next_line = re.sub(r'(?i)\s*(?:-\s*correct\s*answer|—\s*correct\s*answer|\s*correct)\s*$', '', next_line)
                        if re.match(r'^[A-D]\)', next_line):
                            mcq_options.append(next_line)
                            j += 1
                        else:
                            break
                    
                    # If we found MCQ options, format them in 2x2 table
                    if len(mcq_options) >= 2:
                        # Create 2x2 table for options
                        table_data = []
                        for k in range(0, len(mcq_options), 2):
                            row = [mcq_options[k] if k < len(mcq_options) else ""]
                            if k + 1 < len(mcq_options):
                                row.append(mcq_options[k + 1])
                            else:
                                row.append("")
                            table_data.append(row)
                        
                        # Create enhanced table with professional styling
                        options_table = Table(table_data, colWidths=[3.2*inch, 3.2*inch])
                        options_table.setStyle(TableStyle([
                            ('FONTSIZE', (0, 0), (-1, -1), 11),
                            ('LEFTPADDING', (0, 0), (-1, -1), 25),
                            ('RIGHTPADDING', (0, 0), (-1, -1), 25),
                            ('TOPPADDING', (0, 0), (-1, -1), 8),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                            ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#f8f9fa')),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
                            ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4a5568')),
                            ('ROWBACKGROUNDS', (0, 0), (-1, -1), [colors.HexColor('#f8f9fa'), colors.white]),
                        ]))
                        
                        story.append(options_table)
                        i = j - 1  # Skip the processed options
                    
                    # Add enhanced spacing and separator after each question
                    story.append(Spacer(1, 15))
                    # Add a subtle separator line between questions
                    story.append(HRFlowable(width="80%", thickness=0.5, color=colors.HexColor('#e2e8f0')))
                    story.append(Spacer(1, 15))
                    
                else:
                    # Regular line (not a question)
                    if not re.match(r'^[A-D]\)', line):  # Skip standalone options
                        story.append(Paragraph(line, question_style))
            
            i += 1
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{quiz.title.replace(' ', '_')}_quiz.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/view')
@login_required
@role_required('teacher')
def view_quiz_pdf(quiz_id):
    """View quiz as PDF in browser"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        quiz = Quiz.query.filter_by(
            id=quiz_id,
            created_by=teacher_id
        ).first()
        
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=50, bottomMargin=50, leftMargin=50, rightMargin=50)
        styles = getSampleStyleSheet()
        story = []
        
        # Enhanced header section with professional styling
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Title'],
            fontSize=20,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=15,
            textColor=colors.HexColor('#2d3748')
        )
        
        course_style = ParagraphStyle(
            'CourseStyle',
            parent=styles['Normal'],
            fontSize=14,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=10,
            textColor=colors.HexColor('#4a5568')
        )
        
        marks_style = ParagraphStyle(
            'MarksStyle',
            parent=styles['Normal'],
            fontSize=12,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=25,
            textColor=colors.HexColor('#e53e3e')
        )
        
        # Add professional header
        story.append(Paragraph(f"<b>{quiz.title}</b>", header_style))
        
        # Add course information if available
        course_info = getattr(quiz, 'course_name', None) or 'General'
        story.append(Paragraph(f"<b>COURSE: {course_info}</b>", course_style))
        
        # Add total marks if available
        total_marks = getattr(quiz, 'marks', None) or 'N/A'
        story.append(Paragraph(f"<b>TOTAL MARKS: {total_marks}</b>", marks_style))
        
        # Add a separator line
        from reportlab.platypus import HRFlowable
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor('#667eea')))
        story.append(Spacer(1, 20))
        
        # Process quiz content to remove unnecessary phrases, document content, and correct answers
        content_lines = quiz.content.split('\n')
        processed_content = []
        skip_document_section = False
        is_mcq_quiz = (getattr(quiz, 'quiz_type', 'mcq') or 'mcq').lower() in ['mcq', 'mixed']
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Skip lines that indicate document content sections
            if any(phrase in line.lower() for phrase in [
                'document content:', 'based on the document:', 'from the document:',
                'according to the document:', 'the document states:', 'document summary:',
                'content summary:', 'extracted content:', 'document text:'
            ]):
                skip_document_section = True
                continue
            
            # Skip lines that look like document content (usually long paragraphs)
            if skip_document_section and (len(line) > 200 or line.count('.') > 3):
                continue
            
            # Reset skip flag when we encounter a question
            if any(phrase in line.lower() for phrase in ['question', 'q.', 'q:']):
                skip_document_section = False
            
            # Skip lines with correct answers for MCQs
            if is_mcq_quiz:
                if (
                    line.lower().startswith('correct answer')
                    or 'correct answer' in line.lower()
                    or re.search(r'(?i)\banswer\s*[:\-–]\s*[A-D]\b', line)
                ):
                    continue
            
            # Skip lines that are just answer explanations
            if any(phrase in line.lower() for phrase in [
                'explanation:', 'because', 'this is correct because',
                'the answer is', 'therefore'
            ]) and len(line) > 50:
                continue
            
            # Clean asterisks and inline answer markers within a line
            # Clean asterisks and inline answer markers within a line
            cleaned_line = line
            if is_mcq_quiz:
                cleaned_line = re.sub(r'(?i)\b(correct\s*answer|answer)\s*[:\-–]?\s*[A-D]\b.*$', '', cleaned_line)
                cleaned_line = re.sub(r'(?i)\s*\((?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\)\s*$', '', cleaned_line)
                cleaned_line = re.sub(r'(?i)\s*\[(?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\]\s*$', '', cleaned_line)
                cleaned_line = re.sub(r'(?i)\s*(?:-\s*correct\s*answer|—\s*correct\s*answer|\s*correct)\s*$', '', cleaned_line)
            cleaned_line = re.sub(r'\*\*(.*?)\*\*', r'\1', cleaned_line)
            cleaned_line = re.sub(r'\*([^*]+)\*', r'\1', cleaned_line)
            cleaned_line = re.sub(r'\*+', '', cleaned_line)
            cleaned_line = cleaned_line.strip()
            if cleaned_line:
                processed_content.append(cleaned_line)
        
        # Create question style
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            fontName='Helvetica-Bold',
            spaceAfter=8,
            spaceBefore=15,
            textColor=colors.HexColor('#2d3748')
        )
        
        option_style = ParagraphStyle(
            'OptionStyle',
            parent=styles['Normal'],
            fontSize=11,
            fontName='Helvetica',
            spaceAfter=4,
            leftIndent=20,
            textColor=colors.HexColor('#4a5568')
        )
        
        # Process and add content
        current_question = ""
        question_number = 1
        
        for line in processed_content:
            # Check if this is a question line
            if any(indicator in line.lower() for indicator in ['question', 'q.', 'q:']):
                if current_question:
                    story.append(Paragraph(current_question, question_style))
                    current_question = ""
                
                # Clean up question text
                clean_line = re.sub(r'^(question\s*\d*[:.]\s*|q\s*\d*[:.]\s*)', '', line, flags=re.IGNORECASE).strip()
                current_question = f"<b>Q{question_number}.</b> {clean_line}"
                question_number += 1
            
            # Check if this is an option line
            elif re.match(r'^[a-d][.)]\s*', line.lower()):
                if current_question:
                    story.append(Paragraph(current_question, question_style))
                    current_question = ""
                
                # Format option
                option_text_raw = line
                if is_mcq_quiz:
                    option_text_raw = re.sub(r'(?i)\s*\((?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\)\s*$', '', option_text_raw)
                    option_text_raw = re.sub(r'(?i)\s*\[(?:correct\s*answer|answer)\s*[:\-–]?\s*[A-D]?\]\s*$', '', option_text_raw)
                    option_text_raw = re.sub(r'(?i)\s*(?:-\s*correct\s*answer|—\s*correct\s*answer|\s*correct)\s*$', '', option_text_raw)
                option_text = re.sub(r'^([a-d])[.)]', r'<b>\1)</b>', option_text_raw, flags=re.IGNORECASE)
                story.append(Paragraph(option_text, option_style))
            
            # Regular content line
            else:
                if current_question:
                    current_question += f" {line}"
                else:
                    # This might be a continuation of a question or standalone content
                    if line and not any(skip_word in line.lower() for skip_word in ['document', 'content', 'summary']):
                        story.append(Paragraph(line, styles['Normal']))
        
        # Add any remaining question
        if current_question:
            story.append(Paragraph(current_question, question_style))
        
        # Build PDF
        doc.build(story)
        buffer.seek(0)
        
        # Return PDF for viewing in browser (not as attachment)
        return send_file(
            buffer,
            as_attachment=False,  # This makes it open in browser instead of downloading
            download_name=f"{quiz.title.replace(' ', '_')}_quiz.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quiz/<int:quiz_id>/delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def delete_quiz(quiz_id):
    """Delete a quiz created by the current teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        quiz = Quiz.query.filter_by(
            id=quiz_id,
            created_by=teacher_id
        ).first()
        
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found'}), 404
        
        # Store quiz title for response message
        quiz_title = quiz.title
        
        # Delete the quiz (this will cascade delete questions and results due to relationships)
        db.session.delete(quiz)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Quiz "{quiz_title}" has been deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/quizzes/bulk_delete', methods=['DELETE'])
@login_required
@role_required('teacher')
def bulk_delete_quizzes():
    """Delete multiple quizzes created by the current teacher"""
    try:
        # Get current teacher ID
        if isinstance(current_user.id, str) and current_user.id.startswith('teacher_'):
            teacher_id = int(current_user.id[8:])
        else:
            teacher_id = int(current_user.id)
        
        # Get quiz IDs from request
        data = request.get_json()
        quiz_ids = data.get('quiz_ids', [])
        
        if not quiz_ids:
            return jsonify({'success': False, 'message': 'No quiz IDs provided'}), 400
        
        # Find quizzes belonging to the current teacher
        quizzes = Quiz.query.filter(
            Quiz.id.in_(quiz_ids),
            Quiz.created_by == teacher_id
        ).all()
        
        if not quizzes:
            return jsonify({'success': False, 'message': 'No valid quizzes found'}), 404
        
        deleted_count = len(quizzes)
        quiz_titles = [quiz.title for quiz in quizzes]
        
        # Delete all found quizzes
        for quiz in quizzes:
            db.session.delete(quiz)
        
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': f'Successfully deleted {deleted_count} quiz{"es" if deleted_count != 1 else ""}',
            'deleted_count': deleted_count,
            'deleted_titles': quiz_titles
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment-results')
@login_required
@role_required('student')
def get_student_assignment_results():
    """Get all auto-graded assignment results for the current student"""
    try:
        # Get current student's session
        student_session = current_user.session
        
        # Get all auto-graded assignment submissions for the current student
        submissions = AssignmentSubmission.query.join(Assignment).filter(
            AssignmentSubmission.student_id == current_user.id,
            AssignmentSubmission.is_auto_graded == True,
            Assignment.session == student_session
        ).order_by(AssignmentSubmission.auto_graded_at.desc()).all()
        
        results_data = []
        for submission in submissions:
            assignment = submission.assignment
            
            # Format the auto-graded date
            auto_graded_date = submission.auto_graded_at.strftime('%Y-%m-%d %H:%M:%S') if submission.auto_graded_at else None
            
            # Get the original filename from the file path
            original_filename = os.path.basename(submission.file_path) if submission.file_path else None
            
            result_data = {
                'id': submission.id,
                'assignment_id': assignment.id,
                'assignment_title': assignment.title,
                'course_name': assignment.course_name,
                'assignment_marks': assignment.marks,
                'auto_grade_score': submission.auto_grade_score,
                'auto_grade_feedback': submission.auto_grade_feedback,
                'auto_graded_at': auto_graded_date,
                'auto_graded_by': submission.auto_graded_by,
                'submitted_at': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S') if submission.submitted_at else None,
                'file_path': submission.file_path,
                'original_filename': original_filename
            }
            results_data.append(result_data)
        
        return jsonify({
            'success': True,
            'results': results_data
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

# Student Quiz routes
@app.route('/student_dashboard')
@login_required
@role_required('student')
def student_dashboard():
    # Get available quizzes from the student's teacher
    available_quizzes = Quiz.query.filter_by(created_by=current_user.teacher_id).all()
    # Get student's quiz results
    quiz_results = current_user.quiz_results
    
    # Get documents organized by course and teacher
    # First, get all course assignments for the student's session
    course_assignments = CourseAssignment.query.filter_by(session=current_user.session).all()
    
    # Group documents by course and teacher
    documents_by_course = {}
    all_documents = []
    
    for course_assignment in course_assignments:
        # Get documents for this course assignment
        documents = Document.query.filter_by(
            course_assignment_id=course_assignment.id,
            shared_with_students=True
        ).all()
        
        if documents:
            course_key = f"{course_assignment.course_name}_{course_assignment.teacher_id}"
            documents_by_course[course_key] = {
                'course_name': course_assignment.course_name,
                'teacher_name': course_assignment.teacher.name,
                'teacher_id': course_assignment.teacher_id,
                'documents': documents
            }
            all_documents.extend(documents)
    
    # Also get documents that might not be linked to course assignments but are shared with the session
    legacy_documents = Document.query.filter_by(
        shared_with_students=True,
        session=current_user.session,
        course_assignment_id=None
    ).all()
    
    # Group legacy documents by session for backward compatibility
    documents_by_session = {}
    if legacy_documents:
        session = current_user.session or 'No Session'
        documents_by_session[session] = legacy_documents
        all_documents.extend(legacy_documents)
    
    return render_template('student_dashboard.html', 
                         quizzes=available_quizzes, 
                         results=quiz_results, 
                         documents=all_documents,
                         documents_by_course=documents_by_course,
                         documents_by_session=documents_by_session)

@app.route('/change_password', methods=['POST'])
@login_required
@role_required('student')
def change_password():
    """Handle student password change requests"""
    try:
        data = request.get_json()
        current_password = data.get('current_password')
        new_password = data.get('new_password')
        confirm_password = data.get('confirm_password')
        
        # Validate input data
        if not all([current_password, new_password, confirm_password]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400
        
        # Check if new passwords match
        if new_password != confirm_password:
            return jsonify({'success': False, 'message': 'New passwords do not match'}), 400
        
        # Check password length
        if len(new_password) < 6:
            return jsonify({'success': False, 'message': 'Password must be at least 6 characters long'}), 400
        
        # Verify current password using flexible checking
        if not check_password_secure(current_user.password, current_password):
            return jsonify({'success': False, 'message': 'Current password is incorrect'}), 401
        
        # Hash new password
        hashed_password = bcrypt.generate_password_hash(new_password).decode('utf-8')
        
        # Update password in database
        current_user.password = hashed_password
        current_user.plain_password = new_password  # Update plain password for superuser display
        
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='password_change',
            description=f'Student {current_user.name} changed password',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Password changed successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error changing password: {str(e)}'}), 500

@app.route('/api/student_courses')
@login_required
@role_required('student')
def get_student_courses():
    """Get all courses assigned to the student's session"""
    try:
        # Get the current student's session
        student_session = current_user.session
        
        # Query courses assigned to the student's session
        courses = db.session.query(
            CourseAssignment.id,
            CourseAssignment.course_name,
            CourseAssignment.session,
            Teacher.name.label('teacher_name')
        ).join(
            Teacher, CourseAssignment.teacher_id == Teacher.id
        ).filter(
            CourseAssignment.session == student_session
        ).all()
        
        # Get student count for this session
        student_count = Student.query.filter_by(session=student_session).count()
        
        # Format the response
        courses_list = []
        for course in courses:
            courses_list.append({
                'id': course.id,
                'course_name': course.course_name,
                'teacher_name': course.teacher_name,
                'session': course.session,
                'student_count': student_count
            })
        
        return jsonify({
            'success': True,
            'courses': courses_list,
            'session': student_session,
            'student_count': student_count
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error fetching courses: {str(e)}'
        }), 500

# Student upload functionality removed - only teachers can upload documents

def allowed_image_file(filename):
    """Check if the uploaded file is an allowed image type"""
    ALLOWED_IMAGE_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'}
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_IMAGE_EXTENSIONS

def allowed_challan_file(filename):
    """Check if the uploaded file is an allowed challan type"""
    ALLOWED_CHALLAN_EXTENSIONS = {'png', 'jpg', 'jpeg', 'pdf'}
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_CHALLAN_EXTENSIONS

@app.route('/upload_profile_picture', methods=['POST'])
@login_required
@role_required('student')
def upload_profile_picture():
    """Handle profile picture upload for students"""
    try:
        if 'profile_picture' not in request.files:
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        file = request.files['profile_picture']
        
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        if not allowed_image_file(file.filename):
            return jsonify({'success': False, 'message': 'Invalid file type. Please upload an image file (PNG, JPG, JPEG, GIF, BMP, WEBP)'}), 400
        
        # Create secure filename with student ID prefix
        filename = secure_filename(file.filename)
        file_extension = filename.rsplit('.', 1)[1].lower()
        new_filename = f"student_{current_user.id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{file_extension}"
        
        # Create profile pictures directory if it doesn't exist
        profile_pics_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'profile_pictures')
        os.makedirs(profile_pics_dir, exist_ok=True)
        
        # Save the file
        file_path = os.path.join(profile_pics_dir, new_filename)
        file.save(file_path)
        
        # Delete old profile picture if it exists
        if current_user.profile_picture:
            old_file_path = os.path.join(app.config['UPLOAD_FOLDER'], current_user.profile_picture)
            if os.path.exists(old_file_path):
                try:
                    os.remove(old_file_path)
                except OSError:
                    pass  # Continue even if old file deletion fails
        
        # Update student's profile picture path in database
        relative_path = f"profile_pictures/{new_filename}"
        current_user.profile_picture = relative_path
        db.session.commit()
        
        # Log the activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='Profile Picture Upload',
            description=f'Student uploaded new profile picture: {new_filename}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Profile picture uploaded successfully',
            'profile_picture_url': f"/uploads/{relative_path}"
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error uploading profile picture: {str(e)}'}), 500

@app.route('/upload_challan', methods=['POST'])
@login_required
@role_required('student')
def upload_challan():
    """Handle challan upload for students"""
    try:
        # Check if student has already uploaded a challan
        if current_user.challan_path:
            return jsonify({'success': False, 'message': 'You have already uploaded a challan. You cannot upload again.'}), 400
        
        if 'challan' not in request.files:
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        file = request.files['challan']
        
        if file.filename == '' or file.filename is None:
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        # Quick file validation without seeking (faster)
        if not allowed_challan_file(file.filename):
            return jsonify({'success': False, 'message': 'Invalid file type. Please upload a PNG, JPEG, or PDF file'}), 400
        
        # Create secure filename with student ID prefix
        filename = secure_filename(file.filename)
        if not filename:
            return jsonify({'success': False, 'message': 'Invalid filename'}), 400
            
        file_extension = filename.rsplit('.', 1)[1].lower()
        new_filename = f"student_{current_user.id}_challan_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{file_extension}"
        
        # Create challans directory if it doesn't exist (cached check)
        challans_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'challans')
        if not os.path.exists(challans_dir):
            os.makedirs(challans_dir, exist_ok=True)
        
        # Save the file directly without additional checks
        file_path = os.path.join(challans_dir, new_filename)
        file.save(file_path)
        
        # Update student's challan path, upload date, and set as unverified
        relative_path = f"challans/{new_filename}"
        current_user.challan_path = relative_path
        current_user.challan_upload_date = datetime.utcnow()
        current_user.is_verified = False  # Set as unverified initially
        
        # Log the activity and commit everything in one transaction
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='Challan Upload',
            description=f'Student uploaded challan: {new_filename}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Challan uploaded successfully! Please wait for verification.',
            'challan_url': f"/uploads/{relative_path}",
            'filename': new_filename
        })
        
    except Exception as e:
        db.session.rollback()
        app.logger.error(f'Challan upload error: {str(e)}')
        return jsonify({'success': False, 'message': f'Error uploading challan: {str(e)}'}), 500

@app.route('/uploads/<path:filename>')
def uploaded_file(filename):
    """Serve uploaded files"""
    return send_file(os.path.join(app.config['UPLOAD_FOLDER'], filename))

@app.route('/chat', methods=['POST'])
@login_required
@role_required('student')
def chat():
    data = request.get_json()
    question = data.get('question')
    document_id = data.get('document_id')
    
    if not question:
        return jsonify({'success': False, 'message': 'Question is required'}), 400
    
    document = None
    if document_id:
        document = db.session.get(Document, document_id)
        if not document or document.uploaded_by != current_user.id:
            return jsonify({'success': False, 'message': 'Document not found'}), 404
    
    # Generate answer based on document content
    answer = generate_simple_answer(question, document.content if document else None)
    
    # Save chat history
    chat_history = ChatHistory(
        user_id=current_user.id,
        document_id=document_id,
        question=question,
        answer=answer
    )
    
    db.session.add(chat_history)
    db.session.commit()
    
    return jsonify({
        'success': True,
        'answer': answer
    })

@app.route('/summarize/<int:document_id>', methods=['POST'])
@login_required
@role_required('student')
def summarize_document(document_id):
    document = Document.query.get_or_404(document_id)
    
    # Get word count from request data
    data = request.get_json() or {}
    word_count = data.get('word_count', 200)  # Default to 200 words
    
    # Validate word count
    if not isinstance(word_count, int) or word_count < 50 or word_count > 1000:
        return jsonify({'success': False, 'message': 'Word count must be between 50 and 1000'}), 400
    
    # Check if student has access to this document through their courses
    student_session = current_user.session
    
    # Check if document belongs to student's session and is accessible
    if document.session != student_session:
        return jsonify({'success': False, 'message': 'Unauthorized - Document not accessible'}), 403
    
    # Additional check: ensure the document is from a course the student is enrolled in
    if document.course_assignment_id:
        course_assignment = CourseAssignment.query.filter_by(
            id=document.course_assignment_id,
            session=student_session
        ).first()
        
        if not course_assignment:
            return jsonify({'success': False, 'message': 'Unauthorized - Course not accessible'}), 403
    
    # Always generate a new summary with the specified word count
    # (Don't use cached summary since word count might be different)
    try:
        # Generate summary with custom word count
        summary = generate_summary(document.content, word_count)
        
        # Update the document's summary (store the latest one)
        document.summary = summary
        db.session.commit()
        
        return jsonify({
            'success': True,
            'summary': summary
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Failed to generate summary: {str(e)}'
        }), 500

@app.route('/download_document/<int:document_id>')
@login_required
def download_document(document_id):
    from flask import send_file
    
    document = Document.query.get_or_404(document_id)
    
    # Check if student can access this document
    if current_user.role == 'student':
        # Students can access documents shared to their session
        if (not document.shared_with_students or 
            document.session != current_user.session):
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    elif current_user.role == 'teacher':
        # Teachers can access their own documents
        if document.teacher_id != current_user.id:
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    else:
        return jsonify({'success': False, 'message': 'Access denied'}), 403
    
    # Construct file path
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], document.filename)
    
    if not os.path.exists(file_path):
        return jsonify({'success': False, 'message': 'File not found'}), 404
    
    return send_file(file_path, as_attachment=True, download_name=document.original_filename)

# New route: View document inline in browser
@app.route('/view_document/<int:document_id>')
@login_required
def view_document(document_id):
    from flask import send_file, render_template, url_for
    import mimetypes, os

    document = Document.query.get_or_404(document_id)

    # Access control similar to download_document
    if current_user.role == 'student':
        # Students can view any document shared to their session
        if (
            not document.shared_with_students or
            document.session != current_user.session
        ):
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    elif current_user.role == 'teacher':
        # Teachers can access their own documents
        if document.teacher_id != current_user.id:
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    else:
        return jsonify({'success': False, 'message': 'Access denied'}), 403

    # Construct file path
    file_path = os.path.join(app.config['UPLOAD_FOLDER'], document.filename)

    if not os.path.exists(file_path):
        return jsonify({'success': False, 'message': 'File not found'}), 404

    # Decide how to display based on extension
    filename = document.original_filename or document.filename
    _, ext = os.path.splitext(filename)
    ext = (ext or '').lower().lstrip('.')

    # Stream PDF/TXT/images inline directly
    if ext in ['pdf', 'png', 'jpg', 'jpeg', 'gif', 'webp', 'txt']:
        mime_type, _ = mimetypes.guess_type(file_path)
        return send_file(
            file_path,
            as_attachment=False,
            download_name=document.original_filename,
            mimetype=mime_type or 'application/octet-stream'
        )

    # For docx/pptx: render viewer page that fetches the protected file
    if ext in ['docx', 'pptx']:
        file_url = url_for('view_document_file', document_id=document.id)
        download_url = url_for('download_document', document_id=document.id)
        return render_template(
            'document_view.html',
            document=document,
            file_url=file_url,
            download_url=download_url,
            ext=ext
        )

    # Fallback: download if unsupported
    return send_file(file_path, as_attachment=True, download_name=document.original_filename)

@app.route('/document_view/<int:document_id>')
@login_required
def document_view_page(document_id):
    """Render an HTML viewer page for a document.
    Supports pdf/images/txt natively and docx/pptx via lightweight JS libraries.
    """
    from flask import jsonify
    import os

    document = Document.query.get_or_404(document_id)

    # Access control: same as inline view
    if current_user.role == 'student':
        if (
            not document.shared_with_students or
            document.session != current_user.session
        ):
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    elif current_user.role == 'teacher':
        if document.teacher_id != current_user.id:
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    else:
        return jsonify({'success': False, 'message': 'Access denied'}), 403

    filename = document.original_filename or document.filename
    _, ext = os.path.splitext(filename)
    ext = (ext or '').lower().lstrip('.')

    file_url = url_for('view_document_file', document_id=document.id)
    download_url = url_for('download_document', document_id=document.id)

    return render_template(
        'document_view.html',
        document=document,
        file_url=file_url,
        download_url=download_url,
        ext=ext
    )

@app.route('/view_document_file/<int:document_id>')
@login_required
def view_document_file(document_id):
    """Protected file stream for viewer JS to fetch binary content."""
    from flask import jsonify
    import os, mimetypes

    document = Document.query.get_or_404(document_id)

    # Access control identical to view_document
    if current_user.role == 'student':
        if (
            not document.shared_with_students or
            document.session != current_user.session
        ):
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    elif current_user.role == 'teacher':
        if document.teacher_id != current_user.id:
            return jsonify({'success': False, 'message': 'Access denied'}), 403
    else:
        return jsonify({'success': False, 'message': 'Access denied'}), 403

    file_path = os.path.join(app.config['UPLOAD_FOLDER'], document.filename)
    if not os.path.exists(file_path):
        return jsonify({'success': False, 'message': 'File not found'}), 404

    mime_type, _ = mimetypes.guess_type(file_path)
    return send_file(
        file_path,
        as_attachment=False,
        download_name=document.original_filename,
        mimetype=mime_type or 'application/octet-stream'
    )

def parse_quiz_content(content):
    """Parse quiz content string into individual questions with marks"""
    if not content:
        return []
    
    questions = []
    content_lines = content.split('\n')
    current_question = None
    current_options = []
    current_answer = None
    def _extract_marks(s):
        m = re.search(r'(?i)(?:\[\s*marks\s*[:\-]\s*(\d+)\s*\]|\(\s*(\d+)\s*marks?\s*\)|\bmarks\s*[:\-]\s*(\d+)\b|\[(\d+)\s*marks?\])', s or '')
        if m:
            for g in m.groups():
                if g:
                    try:
                        return int(g)
                    except:
                        pass
        return None
    
    for line in content_lines:
        line = line.strip()
        # Remove common markdown/bullet formatting that can precede headers/options
        line = re.sub(r'^\s*[*•\-]+\s*', '', line)
        line = re.sub(r'\*\*(.*?)\*\*', r'\1', line)  # strip bold
        line = re.sub(r'\*(.*?)\*', r'\1', line)        # strip italics
        if not line:
            continue
            
        # Skip unnecessary lines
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
            'document content:',
            'teacher\'s specific instructions:'
        ]
        
        if any(phrase in line.lower() for phrase in skip_phrases):
            continue
            
        # Skip document content sections
        if 'document content' in line.lower() and ('to base' in line.lower() or ':' in line):
            continue
            
        # Check if this is a question line
        question_match = re.match(r'^\s*(?:Question\s*#?\s*\d+|Q\s*#?\s*\d+|\d+)\s*(?:[:\.\-–—]|::)?\s*(.*)$', line, re.IGNORECASE)
        if question_match:
            # Save previous question if exists
            if current_question:
                mk = _extract_marks(current_question['text'])
                marks = mk if mk is not None else 1
                current_question['text'] = re.sub(r'(?is)\s*\[\s*marks\s*[:\-]\s*\d+\s*\]|\s*\(\s*\d+\s*marks?\s*\)|\s*\bmarks\s*[:\-]\s*\d+\b|\s*\[(\d+)\s*marks?\]', '', current_question['text'], flags=re.IGNORECASE).strip()
                
                current_question['points'] = marks
                current_question['options'] = current_options
                current_question['correct_answer'] = current_answer
                questions.append(current_question)
            
            # Start new question
            current_question = {
                'id': len(questions) + 1,
                'text': question_match.group(1).strip(),
                'points': 1,
                'options': [],
                'correct_answer': None
            }
            current_options = []
            current_answer = None
            continue
        
        # Check for MCQ options (A), B), C), D))
        option_match = re.match(r'^\s*([-*•]\s*)?([A-D])[\)\.\-–—]\s*(.*)', line, re.IGNORECASE)
        if option_match and current_question:
            option_letter = option_match.group(2).upper()
            option_text = option_match.group(3).strip()
            current_options.append({
                'letter': option_letter,
                'text': option_text
            })
            continue
        
        # Check for correct answer (MCQ letter or theoretical text)
        if re.search(r'(?i)\b(correct\s*answer|answer|solution)\s*[:\-]', line):
            letter_match = re.search(r'(?i)\bcorrect\s*answer\s*[:\-]\s*([A-D])\b', line)
            if letter_match:
                current_answer = letter_match.group(1).upper()
            else:
                text_part = re.sub(r'(?i)\b(correct\s*answer|answer|solution)\s*[:\-]\s*', '', line).strip()
                if text_part:
                    current_answer = text_part
            continue
        
        # Marks on separate line
        if current_question and re.search(r'(?i)\bmarks\b|\bpoints\b', line):
            mk = _extract_marks(line)
            if mk is not None:
                current_question['points'] = mk
            # Append to text so that any residual pattern is cleaned later
            current_question['text'] += ' ' + line
            continue
        
        # If we have a current question and this line doesn't match any pattern, 
        # it might be a continuation of the question text
        if current_question and not option_match:
            current_question['text'] += ' ' + line
    
    # Don't forget the last question
    if current_question:
        mk = _extract_marks(current_question['text'])
        marks = mk if mk is not None else (current_question.get('points') or 1)
        current_question['text'] = re.sub(r'(?is)\s*\[\s*marks\s*[:\-]\s*\d+\s*\]|\s*\(\s*\d+\s*marks?\s*\)|\s*\bmarks\s*[:\-]\s*\d+\b|\s*\[(\d+)\s*marks?\]', '', current_question['text'], flags=re.IGNORECASE).strip()
        
        current_question['points'] = marks
        current_question['options'] = current_options
        current_question['correct_answer'] = current_answer
        questions.append(current_question)
    
    return questions

@app.route('/take_quiz/<int:quiz_id>')
@login_required
@role_required('student')
def take_quiz(quiz_id):
    quiz = Quiz.query.get_or_404(quiz_id)
    
    if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
        student_id = int(current_user.id[8:])
    else:
        student_id = int(current_user.id)
    enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
    course_ids = [e.course_assignment_id for e in enrollments]
    if quiz.course_assignment_id not in course_ids or not quiz.shared_with_students:
        flash('You are not authorized to take this quiz', 'error')
        return redirect(url_for('student_dashboard'))
    
    # Check if student has already taken this quiz
    existing_result = QuizResult.query.filter_by(student_id=current_user.id, quiz_id=quiz_id).first()
    if existing_result:
        flash('You have already taken this quiz', 'info')
        return redirect(url_for('student_dashboard'))
    
    # Get questions from the Question model (new system)
    questions_model = Question.query.filter_by(quiz_id=quiz_id).all()
    questions = questions_model

    def _has_mcq_options(qs):
        try:
            return any((q.question_type == 'mcq') and (q.option_a or q.option_b or q.option_c or q.option_d) for q in qs)
        except Exception:
            return False

    parsed_questions = parse_quiz_content(quiz.content)
    if (not questions_model) or (len(parsed_questions) > len(questions_model)):
        questions = parsed_questions
    
    # Get access settings for time limit
    setting = QuizAccessSetting.query.filter_by(quiz_id=quiz_id).first()
    time_limit_minutes = setting.time_limit_minutes if setting else None
    return render_template('take_quiz.html', quiz=quiz, questions=questions, time_limit_minutes=time_limit_minutes, student_id=student_id)

@app.route('/submit_quiz/<int:quiz_id>', methods=['POST'])
@login_required
@role_required('student')
def submit_quiz(quiz_id):
    quiz = Quiz.query.get_or_404(quiz_id)
    
    if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
        student_id = int(current_user.id[8:])
    else:
        student_id = int(current_user.id)
    enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
    course_ids = [e.course_assignment_id for e in enrollments]
    if quiz.course_assignment_id not in course_ids:
        return jsonify({'error': 'You are not enrolled in this course'}), 403
    
    # Check if already submitted
    existing_result = QuizResult.query.filter_by(student_id=current_user.id, quiz_id=quiz_id).first()
    existing_student_result = StudentQuizResult.query.filter_by(student_id=student_id, quiz_id=quiz_id).first()
    if existing_result:
        return jsonify({'success': False, 'message': 'Quiz already submitted'}), 400
    if existing_student_result:
        return jsonify({'success': False, 'message': 'Quiz already submitted'}), 400
    
    # Handle both JSON and form data
    if request.is_json:
        data = request.get_json()
        answers = data.get('answers', {})
        try:
            tt_val = int(data.get('time_taken') or 0)
        except Exception:
            tt_val = 0
    else:
        # Form data from take_quiz.html
        answers = {}
        for key, value in request.form.items():
            if key.startswith('question_'):
                question_id = key.replace('question_', '')
                answers[question_id] = value
        try:
            tt_val = int(request.form.get('time_taken') or 0)
        except Exception:
            tt_val = 0
    try:
        answers["__time_taken__"] = int(tt_val or 0)
    except Exception:
        pass
    
    # Prepare unified question source for AI autograding
    if hasattr(quiz, 'questions') and quiz.questions:
        questions_source = []
        for q in quiz.questions:
            options = []
            if q.question_type == 'mcq':
                if q.option_a:
                    options.append({'letter': 'A', 'text': q.option_a})
                if q.option_b:
                    options.append({'letter': 'B', 'text': q.option_b})
                if q.option_c:
                    options.append({'letter': 'C', 'text': q.option_c})
                if q.option_d:
                    options.append({'letter': 'D', 'text': q.option_d})
            questions_source.append({
                'id': str(q.id),
                'text': q.question_text,
                'type': q.question_type,
                'options': options,
                'correct_answer': q.correct_answer,
                'points': q.points or 1
            })
    else:
        parsed = parse_quiz_content(quiz.content)
        questions_source = []
        for q in parsed:
            questions_source.append({
                'id': str(q.get('id', '')),
                'text': q.get('question_text') or q.get('text'),
                'type': 'mcq' if q.get('options') else 'theoretical',
                'options': q.get('options') or [],
                'correct_answer': q.get('correct_answer'),
                'points': q.get('points', 1)
            })
    
    total_points = sum(int(item.get('points') or 1) for item in questions_source)
    
    def _norm_choice(v):
        s = str(v).strip().upper() if v is not None else None
        if not s:
            return None
        if s in ('A', 'B', 'C', 'D'):
            return s
        m = re.search(r"\b([A-D])\b", s)
        return m.group(1) if m else None
    
    # Gemini 2.5 Pro autograding
    ai_total_awarded = None
    ai_awarded_map = {}
    try:
        grading_prompt_parts = [
            "You are a strict, fair academic grader.",
            f"Grade the following quiz. Total marks: {total_points}.",
            "Return ONLY valid JSON using this schema:",
            """{
  "total_awarded": <number>,
  "questions": [
    {"id": "<string>", "awarded": <number>, "max": <number>}
  ]
}""",
            "Rules:",
            "- For MCQs: award full marks ONLY if student's choice matches the given correct option letter. If no correct letter is provided, award 0.",
            "- For theoretical: evaluate answer quality against the provided correct text if available; otherwise, use question text as context and award 0–max fairly.",
            "- Do not include any extra text. JSON only."
        ]
        grading_prompt_parts.append("Questions and answers:")
        for q in questions_source:
            q_id = q['id']
            student_ans = str(answers.get(q_id, '') or '').strip()
            opt_lines = ""
            if q['type'] == 'mcq' and q.get('options'):
                opt_lines = "\n".join([f"{opt['letter']}) {opt['text']}" for opt in q['options']])
            grading_prompt_parts.append(
                f"ID: {q_id}\nType: {q['type']}\nPoints: {q['points']}\nQuestion: {q['text']}\nOptions:\n{opt_lines}\nCorrect: {q.get('correct_answer') or ''}\nStudent: {student_ans}"
            )
        grading_prompt = "\n\n".join(grading_prompt_parts)
        ai_response = ask_gemini(grading_prompt, model="gemini-2.5-pro")
        if not ai_response.startswith('ERROR'):
            try:
                js_start = ai_response.find('{')
                js_end = ai_response.rfind('}') + 1
                blob = ai_response[js_start:js_end] if js_start != -1 and js_end != -1 else ai_response
                parsed = json.loads(blob)
                ai_total_awarded = float(parsed.get('total_awarded', 0))
                for item in parsed.get('questions', []):
                    qid = str(item.get('id', ''))
                    aw = item.get('awarded', 0)
                    mx = next((int(q['points']) for q in questions_source if str(q['id']) == qid), None)
                    try:
                        aw_num = float(aw)
                    except Exception:
                        aw_num = 0.0
                    if mx is not None:
                        aw_num = max(0.0, min(aw_num, float(mx)))
                    ai_awarded_map[qid] = int(round(aw_num))
                if ai_awarded_map:
                    ai_total_awarded = sum(ai_awarded_map.values())
            except Exception:
                ai_total_awarded = None
    except Exception:
        ai_total_awarded = None
    
    # Fallback local scoring if AI failed
    score = 0
    if ai_total_awarded is None:
        for q in questions_source:
            qid = q['id']
            pts = int(q.get('points') or 1)
            user_answer = str(answers.get(qid, '') or '').strip()
            if q['type'] == 'mcq':
                ua = _norm_choice(user_answer)
                ca = _norm_choice(q.get('correct_answer'))
                if ua and ca and ua == ca:
                    score += pts
            else:
                ct = str(q.get('correct_answer') or '').strip()
                if ct and ct.upper() not in ('A','B','C','D'):
                    nt = _normalize_ans_text(user_answer)
                    ct_norm = _normalize_ans_text(ct)
                    awarded, _, _ = _compute_theoretical_award(nt, ct_norm, pts)
                    score += awarded
                else:
                    nt = _normalize_ans_text(user_answer)
                    qt_norm = _normalize_ans_text(str(q.get('text') or ''))
                    ratio = SequenceMatcher(None, nt, qt_norm).ratio()
                    sig = re.findall(r'\b[a-z0-9]{4,}\b', qt_norm)
                    uniq = list(dict.fromkeys(sig))
                    matches = sum(1 for w in uniq if w in nt)
                    coverage = (matches / len(uniq)) if uniq else 0
                    if ratio >= 0.6 and coverage >= 0.5:
                        score += max(1, int(round(pts * 0.5)))
    else:
        score = int(ai_total_awarded)
        for qid, aw in ai_awarded_map.items():
            answers[f"__awarded__{qid}"] = aw
        answers["__ai_total__"] = score
    
    
    # Save result (prioritize StudentQuizResult)
    student_result = StudentQuizResult(
        student_id=student_id,
        quiz_id=quiz_id,
        score=score,
        total_questions=total_points,
        answers=json.dumps(answers)
    )
    db.session.add(student_result)
    db.session.commit()
    try:
        _publish_quiz_submission_event_for_quiz(quiz_id)
        _create_quiz_notification_for_teacher(quiz_id)
    except Exception:
        pass
    # Attempt legacy QuizResult for backward compatibility separately (non-blocking)
    try:
        legacy_result = QuizResult(
            student_id=getattr(current_user, 'id', None),
            quiz_id=quiz_id,
            score=score,
            total_questions=total_points,
            answers=json.dumps(answers)
        )
        db.session.add(legacy_result)
        db.session.commit()
    except Exception:
        db.session.rollback()
    try:
        answers_dict = answers if isinstance(answers, dict) else {}
        questions_source = quiz.questions if hasattr(quiz, 'questions') and quiz.questions else parse_quiz_content(quiz.content)
        prompt_parts = [
            f"Provide concise, professional feedback for quiz '{quiz.title}'.",
            "Use bullet points per question with constructive guidance.",
            "Keep language simple and formal."
        ]
        for q in questions_source:
            if hasattr(q, 'id'):
                q_id = str(q.id)
                q_text = getattr(q, 'question_text', None)
                correct = getattr(q, 'correct_answer', None)
            else:
                q_id = str(q.get('id', ''))
                q_text = q.get('question_text') or q.get('text')
                correct = q.get('correct_answer')
            student_ans = answers_dict.get(q_id, '')
            if q_text:
                prompt_parts.append(
                    f"Question: {q_text}\nCorrect: {correct or 'N/A'}\nStudent: {student_ans or 'N/A'}"
                )
        prompt = "\n\n".join(prompt_parts)
        ai_text = ask_gemini(prompt, model="gemini-2.5-pro")
        try:
            ai_text = _re.sub(r"^\s*Here(?:\s+is|'?s)\s+your\s+feedback[^\r\n]*[\r\n]?", "", ai_text, flags=_re.IGNORECASE|_re.MULTILINE)
            ai_text = ai_text.strip()
        except Exception:
            pass
        percentage = round((score / total_points * 100), 2) if total_points > 0 else 0
        student_obj = db.session.get(Student, student_id)
        student_name = getattr(student_obj, 'name', None) if student_obj else None
        feedback_html = (
            f"<div style='font-family:Segoe UI,Arial,sans-serif;'>"
            f"<div style='background:#f9fafb;border-left:4px solid #0d6efd;border-radius:8px;padding:12px;'>"
            f"<div style='white-space:pre-wrap;color:#374151;font-size:0.95rem;line-height:1.5'>{ai_text}</div>"
            f"</div>"
            f"</div>"
        )
        entry = AIQuizFeedback(result_id=student_result.id, feedback_html=feedback_html)
        db.session.add(entry)
        db.session.commit()
    except Exception:
        pass
    
    # Log activity
    activity = ActivityLog(
        user_id=current_user.id,
        activity_type='submit_quiz',
        description=f'Submitted quiz: {quiz.title} (Score: {score}/{total_points})',
        ip_address=request.remote_addr
    )
    db.session.add(activity)
    db.session.commit()
    
    if request.is_json:
        return jsonify({
            'success': True,
            'score': score,
            'total_points': total_points,
            'percentage': round((score / total_points * 100), 2) if total_points > 0 else 0
        })
    else:
        flash('Quiz submitted successfully', 'success')
        return redirect(url_for('student_view_quiz_result', result_id=student_result.id))

@app.route('/contact-sales', methods=['POST'])
def contact_sales():
    try:
        data = request.get_json()
        
        # Extract form data
        first_name = data.get('firstName', '')
        last_name = data.get('lastName', '')
        email = data.get('email', '')
        country_code = data.get('countryCode', '')
        phone = data.get('phone', '')
        address = data.get('address', '')
        product_description = data.get('productDescription', '')
        
        # Validate required fields
        if not all([first_name, last_name, email, phone, address, product_description]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400
        
        # Get user email if provided (for authenticated users)
        user_email = data.get('userEmail')
        user_name = data.get('userName')
        
        # Send emails to both sales team and customer
        sales_success = send_contact_sales_email(
            first_name, last_name, email, country_code, phone, address, product_description, user_email, user_name
        )
        
        customer_success = send_customer_confirmation_email(
            first_name, last_name, email
        )
        
        if sales_success and customer_success:
            return jsonify({'success': True, 'message': 'Contact form submitted successfully. You will receive a confirmation email shortly.'})
        elif sales_success:
            return jsonify({'success': True, 'message': 'Contact form submitted successfully to our sales team.'})
        else:
            return jsonify({'success': False, 'message': 'Email service is currently unavailable. Please contact us directly at rajaazkeel20218@gmail.com or try again later.'}), 500
            
    except Exception as e:
        print(f"Error in contact_sales: {str(e)}")
        return jsonify({'success': False, 'message': 'Internal server error'}), 500

def send_contact_sales_email(first_name, last_name, email, country_code, phone, address, product_description, user_email=None, user_name=None):
    try:
        # Email configuration
        smtp_server = "smtp.gmail.com"
        smtp_port = 587
        
        # Use user's email as sender if provided (authenticated user), otherwise use system email
        if user_email:
            sender_email = user_email
            sender_password = os.getenv('SENDER_PASSWORD')  # This won't work for user emails
            sender_display_name = user_name if user_name else f"{first_name} {last_name}"
        else:
            sender_email = os.getenv('SENDER_EMAIL')
            sender_password = os.getenv('SENDER_PASSWORD')
            sender_display_name = "Virtual Teaching Assistant"
        
        recipient_email = "rajaazkeel20218@gmail.com"
        
        # For user emails, we need to use a different approach since we don't have their password
        if user_email:
            # Use system email but set reply-to as user email
            actual_sender_email = os.getenv('SENDER_EMAIL')
            actual_sender_password = os.getenv('SENDER_PASSWORD')
            
            if not actual_sender_email or not actual_sender_password:
                print("System email credentials not configured properly in .env file")
                return False
                
            # Create message
            msg = MIMEMultipart()
            msg['From'] = f"{sender_display_name} <{actual_sender_email}>"
            msg['Reply-To'] = user_email
            msg['To'] = recipient_email
            msg['Subject'] = f"New Contact Sales Inquiry from {first_name} {last_name} (via {user_email})"
            
            # Email body
            body = f"""
New Contact Sales Inquiry (Sent by authenticated user)

Sender Information:
User: {sender_display_name}
User Email: {user_email}

Customer Information:
Name: {first_name} {last_name}
Email: {email}
Phone: {country_code} {phone}
Address: {address}

Product Description:
{product_description}

This inquiry was submitted through the Virtual Teaching Assistant website by an authenticated user.
Please respond to the customer at: {email}
User who sent this: {user_email}
            """
            
            sender_email = actual_sender_email
            sender_password = actual_sender_password
        else:
            # Check if email credentials are configured
            if not sender_email or not sender_password or sender_email == 'your-app-email@gmail.com':
                print("Email credentials not configured properly in .env file")
                print("Please update SENDER_EMAIL and SENDER_PASSWORD in .env file with valid Gmail credentials")
                return False
            
            # Create message
            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = recipient_email
            msg['Subject'] = f"New Contact Sales Inquiry from {first_name} {last_name}"
            
            # Email body
            body = f"""
New Contact Sales Inquiry

Customer Information:
Name: {first_name} {last_name}
Email: {email}
Phone: {country_code} {phone}
Address: {address}

Product Description:
{product_description}

This inquiry was submitted through the Virtual Teaching Assistant website.
Please respond to the customer at: {email}
            """
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Send email
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(sender_email, sender_password)
        text = msg.as_string()
        server.sendmail(sender_email, recipient_email, text)
        server.quit()
        
        print(f"Sales email sent successfully to {recipient_email}")
        return True
        
    except Exception as e:
        print(f"Error sending sales email: {str(e)}")
        return False

def send_customer_confirmation_email(first_name, last_name, customer_email):
    try:
        # Email configuration
        smtp_server = "smtp.gmail.com"
        smtp_port = 587
        sender_email = os.getenv('SENDER_EMAIL')
        sender_password = os.getenv('SENDER_PASSWORD')
        
        # Check if email credentials are configured
        if not sender_email or not sender_password or sender_email == 'your-app-email@gmail.com':
            print("Email credentials not configured properly in .env file")
            return False
        
        # Create message
        msg = MIMEMultipart()
        msg['From'] = sender_email
        msg['To'] = customer_email
        msg['Subject'] = "Thank you for contacting Virtual Teaching Assistant"
        
        # Email body
        body = f"""
Dear {first_name} {last_name},

Thank you for your interest in Virtual Teaching Assistant!

We have received your contact sales inquiry and our team will review your request shortly. You can expect to hear back from us within 24-48 hours.

If you have any urgent questions, please don't hesitate to reach out to us.

Best regards,
Virtual Teaching Assistant Sales Team

This is an automated confirmation email. Please do not reply to this message.
        """
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Send email
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(sender_email, sender_password)
        text = msg.as_string()
        server.sendmail(sender_email, customer_email, text)
        server.quit()
        
        print(f"Confirmation email sent successfully to {customer_email}")
        return True
        
    except Exception as e:
        print(f"Error sending confirmation email: {str(e)}")
        return False

# Student Assignment routes
@app.route('/api/student/assignments')
@login_required
@role_required('student')
def get_student_assignments():
    """Get all assignments shared with the current student"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        if not course_ids:
            assignments = []
        else:
            assignments = Assignment.query.filter(
                Assignment.shared_with_students.is_(True),
                Assignment.course_assignment_id.in_(course_ids)
            ).order_by(Assignment.created_at.desc()).all()
        
        assignments_data = []
        for assignment in assignments:
            # Check if student has submitted this assignment
            submission = AssignmentSubmission.query.filter_by(
                assignment_id=assignment.id,
                student_id=current_user.id
            ).first()
            
            # Get teacher comments for this submission if it exists
            comments = []
            has_unseen_comments = False
            if submission:
                assignment_comments = AssignmentComment.query.filter_by(
                    submission_id=submission.id
                ).order_by(AssignmentComment.created_at.desc()).all()
                
                # Check if there are any unseen comments
                has_unseen_comments = any(not comment.comment_seen for comment in assignment_comments)
                
                comments = [{
                    'id': comment.id,
                    'comment': comment.comment_text,
                    'created_at': comment.created_at.isoformat(),
                    'teacher_name': comment.teacher.name if comment.teacher else 'Unknown',
                    'comment_seen': comment.comment_seen
                } for comment in assignment_comments]
            
            assignment_data = {
                'id': assignment.id,
                'title': assignment.title,
                'course_name': assignment.course_name,
                'session': assignment.session,
                'marks': assignment.marks,
                'due_date': assignment.due_date.isoformat(),
                'created_at': assignment.created_at.isoformat(),
                'teacher_name': assignment.teacher.name if assignment.teacher else 'Unknown',
                'submission_status': 'submitted' if submission else 'not_submitted',
                'submission_id': submission.id if submission else None,
                'submitted_at': submission.submitted_at.isoformat() if submission else None,
                'submission_file': submission.file_path if submission else None,
                'comments': comments,
                'has_unseen_comments': has_unseen_comments,
                'is_verified': submission.is_verified if submission else False,
                'verified_at': submission.verified_at.isoformat() if submission and submission.verified_at else None,
                'verified_by': submission.verifier.name if submission and submission.verifier else None
            }
            assignments_data.append(assignment_data)
        
        return jsonify({
            'success': True,
            'assignments': assignments_data
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment/<int:assignment_id>/download')
@login_required
@role_required('student')
def download_student_assignment_pdf(assignment_id):
    """Download assignment as PDF for students"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        assignment = None if not course_ids else Assignment.query.filter(
            Assignment.id == assignment_id,
            Assignment.shared_with_students.is_(True),
            Assignment.course_assignment_id.in_(course_ids)
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found or not shared'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=72, bottomMargin=72)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header Section
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Normal'],
            fontSize=14,
            spaceAfter=8,
            alignment=1  # Center alignment
        )
        
        # Assignment Title (Larger, Bold)
        title_style = ParagraphStyle(
            'AssignmentTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            textColor=colors.black
        )
        story.append(Paragraph(f"<b>{assignment.title}</b>", title_style))
        
        # Course Information in professional format
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=4,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Course:</b> {assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {assignment.session}", info_style))
        story.append(Paragraph(f"<b>Total Marks:</b> {assignment.marks}", info_style))
        story.append(Paragraph(f"<b>Due Date:</b> {assignment.due_date.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Process assignment content to remove unnecessary phrases
        content_lines = assignment.content.split('\n')
        processed_content = []
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Skip unnecessary descriptive phrases and headers
            skip_phrases = [
                'this document describes',
                'according to document',
                'this assignment contains',
                'please answer',
                'instructions:',
                'note:',
                'based on the provided document',
                'from the uploaded material',
                'assignment overview:',
                'assignment instructions:',
                'please',
                'submit',
                'deadline',
                'evaluation criteria',
                'grading',
                'academic integrity'
            ]
            
            # Skip section headers
            if line.startswith('#') or line.lower().startswith('assignment overview'):
                continue
            
            # Check if line contains any skip phrases
            should_skip = any(phrase in line.lower() for phrase in skip_phrases)
            
            # Only include question lines
            if not should_skip and (line.startswith('Q') or line.startswith('1.') or line.startswith('2.') or 
                                   line.startswith('3.') or line.startswith('4.') or line.startswith('5.')):
                processed_content.append(line)
        
        # Display assignment content with proper formatting
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=12,
            leftIndent=0
        )
        
        for line in processed_content:
            if line:
                # Format question numbers and marks in bold
                formatted_line = re.sub(r'^(Q\d+\.|\d+\.)', r'<b>\1</b>', line)
                formatted_line = re.sub(r'(\[\d+\s*marks?\])', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                formatted_line = re.sub(r'(\(\d+\s*marks?\))', r'<b>\1</b>', formatted_line, flags=re.IGNORECASE)
                
                story.append(Paragraph(formatted_line, question_style))
        
        # Add spacing before the note
        story.append(Spacer(1, 30))
        
        # Red note at the end
        note_style = ParagraphStyle(
            'NoteStyle',
            parent=styles['Normal'],
            fontSize=12,
            textColor=colors.red,
            alignment=1,  # Center alignment
            spaceAfter=20
        )
        story.append(Paragraph("<b>Note: Duplicate assignments will not be accepted.</b>", note_style))
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{assignment.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_submission/<int:assignment_id>')
@login_required
@role_required('student')
def get_student_assignment_submission(assignment_id):
    """Get assignment submission details for a specific assignment"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Get the submission for this assignment by this student
        submission = AssignmentSubmission.query.filter_by(
            assignment_id=assignment_id,
            student_id=student_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'No submission found for this assignment'}), 404
        
        # Get assignment details
        assignment = Assignment.query.get(assignment_id)
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Get comments for this submission
        comments = AssignmentComment.query.filter_by(submission_id=submission.id).all()
        
        # Mark all comments as seen when student views the submission
        for comment in comments:
            if not comment.comment_seen:
                comment.comment_seen = True
        
        # Commit the changes to mark comments as seen
        db.session.commit()
        
        comments_data = [{
            'id': comment.id,
            'comment_text': comment.comment_text,
            'created_at': comment.created_at.strftime('%Y-%m-%d %H:%M:%S'),
            'teacher_name': comment.teacher.name if comment.teacher else 'Unknown'
        } for comment in comments]
        
        submission_data = {
            'id': submission.id,
            'assignment_id': assignment.id,
            'assignment_title': assignment.title,
            'course_name': assignment.course_name,
            'session': assignment.session,
            'original_filename': submission.original_filename,
            'submitted_at': submission.submitted_at.strftime('%Y-%m-%d %H:%M:%S'),
            'student_comment': submission.student_comment,  # Include student comment
            'teacher_comments': comments_data,  # Rename to match frontend expectation
            'is_verified': submission.is_verified,
            'verified_at': submission.verified_at.strftime('%Y-%m-%d %H:%M:%S') if submission.verified_at else None,
            'verified_by': submission.verified_by
        }
        
        return jsonify({
            'success': True,
            'submission': submission_data
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/download_submission/<int:submission_id>')
@login_required
@role_required('student')
def download_student_submission(submission_id):
    """Download a student's own submitted assignment file"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Get the submission and verify it belongs to this student
        submission = AssignmentSubmission.query.filter_by(
            id=submission_id,
            student_id=student_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'Submission not found or access denied'}), 404
        
        file_path = submission.file_path
        if not os.path.exists(file_path):
            return jsonify({'success': False, 'message': 'File not found'}), 404
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=submission.original_filename
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_submission/<int:assignment_id>/delete', methods=['DELETE'])
@login_required
@role_required('student')
def delete_student_assignment_submission(assignment_id):
    """Delete a student's own assignment submission"""
    try:
        # Get current student ID
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        
        # Get the submission and verify it belongs to this student
        submission = AssignmentSubmission.query.filter_by(
            assignment_id=assignment_id,
            student_id=student_id
        ).first()
        
        if not submission:
            return jsonify({'success': False, 'message': 'Submission not found or access denied'}), 404
        
        # Check if submission is verified - prevent deletion of verified submissions
        if submission.is_verified:
            return jsonify({'success': False, 'message': 'Cannot delete verified assignment submission'}), 403
        
        # Delete the physical file if it exists
        if submission.file_path and os.path.exists(submission.file_path):
            try:
                os.remove(submission.file_path)
            except OSError as e:
                print(f"Error deleting file {submission.file_path}: {e}")
        
        # Delete all comments associated with this submission
        AssignmentComment.query.filter_by(submission_id=submission.id).delete()
        
        # Delete the submission record from database
        db.session.delete(submission)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Assignment submission deleted successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/quizzes')
@login_required
@role_required('student')
def get_student_quizzes():
    """Get shared quizzes for current student's session"""
    try:
        student_session = current_user.session
        
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        quizzes = [] if not course_ids else db.session.query(Quiz).join(
            QuizAccessSetting, QuizAccessSetting.quiz_id == Quiz.id
        ).filter(
            Quiz.shared_with_students.is_(True),
            Quiz.course_assignment_id.in_(course_ids)
        ).order_by(Quiz.id.desc()).all()
        
        quiz_list = []
        for quiz in quizzes:
            quiz_list.append({
                'id': quiz.id,
                'title': quiz.title,
                'course_name': quiz.course_name,
                'session': quiz.session,
                'questions_count': quiz.questions_count,
                'marks': quiz.marks,
                'due_date': quiz.due_date.isoformat() if quiz.due_date else None,
                'quiz_type': quiz.quiz_type,
                'created_at': quiz.created_at.isoformat() if quiz.created_at else None,
                'teacher_name': quiz.teacher_creator.name if quiz.teacher_creator else 'Unknown'
            })
        
        return jsonify({
            'success': True,
            'quizzes': quiz_list
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/quiz/<int:quiz_id>/download')
@login_required
@role_required('student')
def download_student_quiz_pdf(quiz_id):
    """Download quiz as PDF for students"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        quiz = None if not course_ids else Quiz.query.filter(
            Quiz.id == quiz_id,
            Quiz.shared_with_students.is_(True),
            Quiz.course_assignment_id.in_(course_ids)
        ).first()
        
        if not quiz:
            return jsonify({'success': False, 'message': 'Quiz not found or not shared'}), 404
        
        # Create PDF in memory
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, topMargin=50, bottomMargin=50, leftMargin=50, rightMargin=50)
        styles = getSampleStyleSheet()
        story = []
        
        # Enhanced header section with professional styling
        header_style = ParagraphStyle(
            'HeaderStyle',
            parent=styles['Title'],
            fontSize=20,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=15,
            textColor=colors.HexColor('#2d3748')
        )
        
        course_style = ParagraphStyle(
            'CourseStyle',
            parent=styles['Normal'],
            fontSize=14,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=10,
            textColor=colors.HexColor('#4a5568')
        )
        
        marks_style = ParagraphStyle(
            'MarksStyle',
            parent=styles['Normal'],
            fontSize=12,
            fontName='Helvetica-Bold',
            alignment=TA_CENTER,
            spaceAfter=25,
            textColor=colors.HexColor('#e53e3e')
        )
        
        # Add professional header
        story.append(Paragraph(f"<b>{quiz.title}</b>", header_style))
        
        # Add course information if available
        course_info = getattr(quiz, 'course_name', None) or 'General'
        story.append(Paragraph(f"<b>COURSE: {course_info}</b>", course_style))
        
        # Add total marks if available
        total_marks = getattr(quiz, 'marks', None) or 'N/A'
        story.append(Paragraph(f"<b>TOTAL MARKS: {total_marks}</b>", marks_style))
        
        # Add a separator line
        from reportlab.platypus import HRFlowable
        story.append(HRFlowable(width="100%", thickness=2, color=colors.HexColor('#667eea')))
        story.append(Spacer(1, 20))
        
        # Process quiz content to remove unnecessary phrases, document content, and correct answers
        content_lines = quiz.content.split('\n')
        processed_content = []
        skip_document_section = False
        
        for line in content_lines:
            line = line.strip()
            if not line:
                continue
            
            # Check if we're entering a document content section
            if 'document content' in line.lower() and ('to base' in line.lower() or ':' in line):
                skip_document_section = True
                continue
            
            # Check if we're exiting document content section (usually when we see "TEACHER'S" or next section)
            if skip_document_section and ('teacher' in line.lower() or 'instructions:' in line.lower() or line.startswith('Question')):
                skip_document_section = False
            
            # Skip lines while in document content section
            if skip_document_section:
                continue
            
            # Skip correct answer lines
            if line.lower().startswith('correct answer:') or 'correct answer:' in line.lower():
                continue
            
            # Skip unnecessary descriptive phrases and section headers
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
                'document content:',
                'teacher\'s specific instructions:'
            ]
            
            # Check if line contains any skip phrases
            should_skip = any(phrase in line.lower() for phrase in skip_phrases)
            
            if not should_skip:
                processed_content.append(line)
        
        # Enhanced question and option styling
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=13,
            fontName='Helvetica-Bold',
            spaceAfter=15,
            spaceBefore=10,
            leftIndent=0,
            textColor=colors.HexColor('#2d3748'),
            leading=18
        )
        
        option_style = ParagraphStyle(
            'OptionStyle',
            parent=styles['Normal'],
            fontSize=11,
            spaceAfter=8,
            leftIndent=25,
            textColor=colors.HexColor('#4a5568'),
            leading=16
        )
        
        # Style for question marks
        marks_highlight_style = ParagraphStyle(
            'MarksHighlightStyle',
            parent=styles['Normal'],
            fontSize=11,
            fontName='Helvetica-Bold',
            textColor=colors.HexColor('#e53e3e')
        )
        
        i = 0
        while i < len(processed_content):
            line = processed_content[i]
            if line:
                # Check if this is a question line
                if re.match(r'^(Question\s+\d+|Q\d+|\d+\.)', line, re.IGNORECASE):
                    # Enhanced formatting for question numbers and marks
                    formatted_line = re.sub(r'^(Question\s+\d+|Q\d+|\d+\.)', r'<font name="Helvetica-Bold" size="13" color="#2d3748">\1</font>', line, flags=re.IGNORECASE)
                    formatted_line = re.sub(r'(\[\d+\s*marks?\])', r'<font name="Helvetica-Bold" size="11" color="#e53e3e">\1</font>', formatted_line, flags=re.IGNORECASE)
                    formatted_line = re.sub(r'(\(\d+\s*marks?\))', r'<font name="Helvetica-Bold" size="11" color="#e53e3e">\1</font>', formatted_line, flags=re.IGNORECASE)
                    
                    story.append(Paragraph(formatted_line, question_style))
                    
                    # Check for MCQ options (A), B), C), D)) in the next lines
                    mcq_options = []
                    j = i + 1
                    while j < len(processed_content) and j < i + 5:  # Look ahead max 4 lines for options
                        next_line = processed_content[j].strip()
                        if re.match(r'^[A-D]\)', next_line):
                            mcq_options.append(next_line)
                            j += 1
                        else:
                            break
                    
                    # If we found MCQ options, format them in 2x2 table
                    if len(mcq_options) >= 2:
                        # Create 2x2 table for options
                        table_data = []
                        for k in range(0, len(mcq_options), 2):
                            row = [mcq_options[k] if k < len(mcq_options) else ""]
                            if k + 1 < len(mcq_options):
                                row.append(mcq_options[k + 1])
                            else:
                                row.append("")
                            table_data.append(row)
                        
                        # Create table with enhanced styling
                        options_table = Table(table_data, colWidths=[3.2*inch, 3.2*inch])
                        options_table.setStyle(TableStyle([
                            ('FONTSIZE', (0, 0), (-1, -1), 11),
                            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
                            ('TEXTCOLOR', (0, 0), (-1, -1), colors.HexColor('#4a5568')),
                            ('LEFTPADDING', (0, 0), (-1, -1), 15),
                            ('RIGHTPADDING', (0, 0), (-1, -1), 15),
                            ('TOPPADDING', (0, 0), (-1, -1), 8),
                            ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
                            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                            ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#f7fafc')),
                            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#e2e8f0')),
                            ('ROWBACKGROUNDS', (0, 0), (-1, -1), [colors.HexColor('#f7fafc'), colors.HexColor('#edf2f7')]),
                        ]))
                        
                        story.append(options_table)
                        i = j - 1  # Skip the processed options
                    
                    # Add enhanced spacing and separator after each question
                    story.append(Spacer(1, 15))
                    # Add a subtle separator line between questions
                    story.append(HRFlowable(width="80%", thickness=0.5, color=colors.HexColor('#e2e8f0')))
                    story.append(Spacer(1, 15))
                    
                else:
                    # Regular line (not a question)
                    if not re.match(r'^[A-D]\)', line):  # Skip standalone options
                        story.append(Paragraph(line, question_style))
            
            i += 1
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{quiz.title.replace(' ', '_')}.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_solutions')
@login_required
@role_required('student')
def get_student_assignment_solutions():
    """Get shared assignment solutions for students"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        assignments_with_solutions = [] if not course_ids else db.session.query(Assignment, AssignmentSolution).join(
            AssignmentSolution, Assignment.id == AssignmentSolution.assignment_id
        ).filter(
            AssignmentSolution.shared_with_students.is_(True),
            Assignment.course_assignment_id.in_(course_ids)
        ).all()
        
        solutions_list = []
        for assignment, solution in assignments_with_solutions:
            solutions_list.append({
                'id': assignment.id,
                'title': assignment.title,
                'course': assignment.course_name,
                'session': assignment.session,
                'due_date': assignment.due_date.strftime('%Y-%m-%d %H:%M') if assignment.due_date else None,
                'created_at': assignment.created_at.strftime('%Y-%m-%d %H:%M'),
                'shared_at': solution.shared_at.strftime('%Y-%m-%d %H:%M') if solution.shared_at else None
            })
        
        return jsonify({
            'success': True,
            'solutions': solutions_list
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_solution/<int:assignment_id>/download')
@login_required
@role_required('student')
def download_student_assignment_solution(assignment_id):
    """Download assignment solution PDF for students with asterisks and hashes removed"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        assignment = None if not course_ids else Assignment.query.filter(
            Assignment.id == assignment_id,
            Assignment.course_assignment_id.in_(course_ids)
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Check if the solution is shared
        assignment_solution = AssignmentSolution.query.filter_by(assignment_id=assignment_id, shared_with_students=True).first()
        
        if not assignment_solution:
            return jsonify({'success': False, 'message': 'Solution not shared or not found'}), 404
        
        # Generate clean PDF in memory (similar to teacher route)
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header - remove asterisks and hashes from title
        clean_title = remove_asterisks_and_hashes(assignment_solution.title)
        title_style = ParagraphStyle(
            'SolutionTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(clean_title, title_style))
        
        # Assignment Information - remove asterisks and hashes from assignment title
        clean_assignment_title = remove_asterisks_and_hashes(assignment.title)
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Assignment:</b> {clean_assignment_title}", info_style))
        story.append(Paragraph(f"<b>Course:</b> {assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {assignment.session}", info_style))
        story.append(Paragraph(f"<b>Generated:</b> {assignment_solution.generated_at.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Solution content - process with new formatting
        formatted_paragraphs = process_solution_content_for_pdf(assignment_solution.content)
        
        # Define styles for different content types
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            leftIndent=0,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'  # Make questions bold
        )
        
        answer_style = ParagraphStyle(
            'AnswerStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=12,
            leftIndent=0,
            alignment=0  # Left alignment
        )
        
        # New: bullet style like teacher PDF
        bullet_style = ParagraphStyle(
            'BulletStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=4,
            leftIndent=40,
            bulletIndent=20,
            alignment=0  # Left alignment
        )
        
        # Add formatted content to story
        for content_type, content_text in formatted_paragraphs:
            if content_type in ('question_header', 'question_text'):
                story.append(Paragraph(content_text, question_style))
            elif content_type == 'answer':
                story.append(Paragraph(content_text, answer_style))
            elif content_type == 'bullet':
                story.append(Paragraph(content_text, bullet_style))
            elif content_type == 'table':
                # New: table styling like teacher PDF
                table_data = content_text  # list of rows
                if table_data:
                    num_cols = len(table_data[0]) if table_data[0] else 1
                    # Available width: page width minus margins (letter size: 8.5" - 2" margins = 6.5")
                    available_width = 6.5 * inch
                    
                    # Calculate content-based column widths
                    col_lengths = []
                    for col_idx in range(num_cols):
                        max_length = 0
                        for row in table_data:
                            if col_idx < len(row):
                                cell_length = len(str(row[col_idx]))
                                max_length = max(max_length, cell_length)
                        col_lengths.append(max_length)
                    
                    total_length = sum(col_lengths)
                    if total_length > 0:
                        col_widths = []
                        min_width = 0.8 * inch  # Minimum column width
                        max_width = 2.5 * inch  # Maximum column width
                        for length in col_lengths:
                            proportional_width = (length / total_length) * available_width
                            width = max(min_width, min(max_width, proportional_width))
                            col_widths.append(width)
                        total_width = sum(col_widths)
                        if total_width > available_width:
                            scale_factor = available_width / total_width
                            col_widths = [w * scale_factor for w in col_widths]
                    else:
                        col_width = available_width / num_cols
                        col_widths = [col_width] * num_cols
                else:
                    col_widths = None
                
                # Wrap cells in Paragraphs for better text wrapping
                wrapped_table_data = []
                for row_idx, row in enumerate(table_data):
                    wrapped_row = []
                    for cell in row:
                        if row_idx == 0:  # Header row
                            cell_style = ParagraphStyle(
                                'TableHeader',
                                fontName='Helvetica-Bold',
                                fontSize=9,
                                alignment=1,  # Center
                                textColor=colors.black,
                                leading=11
                            )
                        else:
                            cell_style = ParagraphStyle(
                                'TableCell',
                                fontName='Helvetica',
                                fontSize=8,
                                alignment=0,  # Left
                                textColor=colors.black,
                                leading=10,
                                wordWrap='LTR'
                            )
                        wrapped_cell = Paragraph(str(cell), cell_style)
                        wrapped_row.append(wrapped_cell)
                    wrapped_table_data.append(wrapped_row)
                
                table = Table(wrapped_table_data, colWidths=col_widths)
                table.setStyle(TableStyle([
                    # Header row styling
                    ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                    ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
                    
                    # Data rows styling
                    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
                    ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                    ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                    ('VALIGN', (0, 1), (-1, -1), 'TOP'),
                    
                    # Grid styling
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
                    
                    # Optimized padding for text wrapping
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                ]))
                story.append(Spacer(1, 8))
                story.append(table)
                story.append(Spacer(1, 8))
            elif content_type == 'spacer':
                story.append(Spacer(1, 12))  # Add blank line between questions        
        doc.build(story)
        buffer.seek(0)
        
        # Clean filename for download
        clean_filename = remove_asterisks_and_hashes(assignment.title).replace(' ', '_')
        
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{clean_filename}_solution.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/student/assignment_solution/<int:assignment_id>/view')
@login_required
@role_required('student')
def view_student_assignment_solution(assignment_id):
    """View assignment solution PDF inline in browser for students"""
    try:
        if isinstance(current_user.id, str) and current_user.id.startswith('student_'):
            student_id = int(current_user.id[8:])
        else:
            student_id = int(current_user.id)
        enrollments = CourseStudentAssignment.query.filter_by(student_id=student_id).all()
        course_ids = [e.course_assignment_id for e in enrollments]
        assignment = None if not course_ids else Assignment.query.filter(
            Assignment.id == assignment_id,
            Assignment.course_assignment_id.in_(course_ids)
        ).first()
        
        if not assignment:
            return jsonify({'success': False, 'message': 'Assignment not found'}), 404
        
        # Check if the solution is shared
        assignment_solution = AssignmentSolution.query.filter_by(
            assignment_id=assignment_id,
            shared_with_students=True
        ).first()
        
        if not assignment_solution:
            return jsonify({'success': False, 'message': 'Solution not shared or not found'}), 404
        
        # Generate PDF in memory for inline viewing
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter)
        styles = getSampleStyleSheet()
        story = []
        
        # Professional Header - remove asterisks and hashes from title
        clean_title = remove_asterisks_and_hashes(assignment_solution.title)
        title_style = ParagraphStyle(
            'SolutionTitle',
            parent=styles['Heading1'],
            fontSize=20,
            spaceAfter=20,
            alignment=1,  # Center alignment
            fontName='Helvetica-Bold'
        )
        story.append(Paragraph(clean_title, title_style))
        
        # Assignment Information - remove asterisks and hashes from assignment title
        clean_assignment_title = remove_asterisks_and_hashes(assignment.title)
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            alignment=1  # Center alignment
        )
        story.append(Paragraph(f"<b>Assignment:</b> {clean_assignment_title}", info_style))
        story.append(Paragraph(f"<b>Course:</b> {assignment.course_name}", info_style))
        story.append(Paragraph(f"<b>Session:</b> {assignment.session}", info_style))
        story.append(Paragraph(f"<b>Generated:</b> {assignment_solution.generated_at.strftime('%B %d, %Y at %I:%M %p')}", info_style))
        story.append(Spacer(1, 30))
        
        # Solution content - process with new formatting
        formatted_paragraphs = process_solution_content_for_pdf(assignment_solution.content)
        
        # Define styles for different content types
        question_style = ParagraphStyle(
            'QuestionStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=6,
            leftIndent=0,
            alignment=0,  # Left alignment
            fontName='Helvetica-Bold'
        )
        
        answer_style = ParagraphStyle(
            'AnswerStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=8,
            leftIndent=20,
            alignment=0  # Left alignment
        )
        
        bullet_style = ParagraphStyle(
            'BulletStyle',
            parent=styles['Normal'],
            fontSize=12,
            spaceAfter=4,
            leftIndent=40,
            bulletIndent=20,
            alignment=0  # Left alignment
        )
        
        # Add formatted content to story
        for content_type, content_text in formatted_paragraphs:
            if content_type in ('question_header', 'question_text'):
                story.append(Paragraph(content_text, question_style))
            elif content_type == 'answer':
                story.append(Paragraph(content_text, answer_style))
            elif content_type == 'bullet':
                story.append(Paragraph(content_text, bullet_style))
            elif content_type == 'table':
                table_data = content_text  # list of rows
                if table_data:
                    num_cols = len(table_data[0]) if table_data[0] else 1
                    available_width = 6.5 * inch
                    
                    # Calculate content-based column widths
                    col_lengths = []
                    for col_idx in range(num_cols):
                        max_length = 0
                        for row in table_data:
                            if col_idx < len(row):
                                cell_length = len(str(row[col_idx]))
                                max_length = max(max_length, cell_length)
                        col_lengths.append(max_length)
                    
                    total_length = sum(col_lengths)
                    if total_length > 0:
                        col_widths = []
                        min_width = 0.8 * inch
                        max_width = 2.5 * inch
                        for length in col_lengths:
                            proportional_width = (length / total_length) * available_width
                            width = max(min_width, min(max_width, proportional_width))
                            col_widths.append(width)
                        total_width = sum(col_widths)
                        if total_width > available_width:
                            scale_factor = available_width / total_width
                            col_widths = [w * scale_factor for w in col_widths]
                    else:
                        col_width = available_width / num_cols
                        col_widths = [col_width] * num_cols
                else:
                    col_widths = None
                
                # Wrap cells in Paragraphs for better text wrapping
                wrapped_table_data = []
                for row_idx, row in enumerate(table_data):
                    wrapped_row = []
                    for cell in row:
                        if row_idx == 0:  # Header row
                            cell_style = ParagraphStyle(
                                'TableHeader',
                                fontName='Helvetica-Bold',
                                fontSize=9,
                                alignment=1,  # Center
                                textColor=colors.black,
                                leading=11
                            )
                        else:
                            cell_style = ParagraphStyle(
                                'TableCell',
                                fontName='Helvetica',
                                fontSize=8,
                                alignment=0,  # Left
                                textColor=colors.black,
                                leading=10,
                                wordWrap='LTR'
                            )
                        wrapped_cell = Paragraph(str(cell), cell_style)
                        wrapped_row.append(wrapped_cell)
                    wrapped_table_data.append(wrapped_row)
                
                table = Table(wrapped_table_data, colWidths=col_widths)
                table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
                    ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
                    ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
                    ('BACKGROUND', (0, 1), (-1, -1), colors.white),
                    ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
                    ('ALIGN', (0, 1), (-1, -1), 'LEFT'),
                    ('VALIGN', (0, 1), (-1, -1), 'TOP'),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
                    ('LEFTPADDING', (0, 0), (-1, -1), 6),
                    ('RIGHTPADDING', (0, 0), (-1, -1), 6),
                    ('TOPPADDING', (0, 0), (-1, -1), 4),
                    ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                ]))
                story.append(Spacer(1, 8))
                story.append(table)
                story.append(Spacer(1, 8))
            elif content_type == 'spacer':
                story.append(Spacer(1, 12))
        
        doc.build(story)
        buffer.seek(0)
        
        # Clean filename for inline viewing
        clean_filename = remove_asterisks_and_hashes(assignment.title).replace(' ', '_')
        
        return send_file(
            buffer,
            as_attachment=False,  # view inline
            download_name=f"{clean_filename}_solution.pdf",
            mimetype='application/pdf'
        )
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


# Utility functions
def allowed_file(filename):
    ALLOWED_EXTENSIONS = {'txt', 'pdf', 'doc', 'docx', 'ppt', 'pptx', 'xls', 'xlsx'}
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_text_from_file(file_path, original_filename):
    """Extract text content from uploaded files"""
    try:
        print(f"DEBUG: Extracting text from {original_filename} at {file_path}")
        
        if original_filename.lower().endswith('.pdf'):
            with open(file_path, 'rb') as file:
                pdf_reader = PdfReader(file)
                text = ''
                for page_num, page in enumerate(pdf_reader.pages):
                    page_text = page.extract_text()
                    text += page_text + '\n'
                    print(f"DEBUG: Extracted {len(page_text)} characters from page {page_num + 1}")
                print(f"DEBUG: Total PDF text extracted: {len(text)} characters")
                return text.strip()
        
        elif original_filename.lower().endswith(('.doc', '.docx')):
            doc = DocxDocument(file_path)
            text = ''
            for para_num, paragraph in enumerate(doc.paragraphs):
                para_text = paragraph.text
                text += para_text + '\n'
                if para_text.strip():  # Only log non-empty paragraphs
                    print(f"DEBUG: Paragraph {para_num + 1}: {len(para_text)} characters")
            print(f"DEBUG: Total DOCX text extracted: {len(text)} characters")
            return text.strip()
        
        elif original_filename.lower().endswith('.txt'):
            with open(file_path, 'r', encoding='utf-8') as file:
                text = file.read()
                print(f"DEBUG: Total TXT text extracted: {len(text)} characters")
                return text.strip()
        
        elif original_filename.lower().endswith(('.ppt', '.pptx')):
            prs = Presentation(file_path)
            text = ''
            for slide_num, slide in enumerate(prs.slides):
                slide_text = ''
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        slide_text += shape.text + '\n'
                text += slide_text
                if slide_text.strip():  # Only log non-empty slides
                    print(f"DEBUG: Slide {slide_num + 1}: {len(slide_text)} characters")
            print(f"DEBUG: Total PPTX text extracted: {len(text)} characters")
            return text.strip()
        
        elif original_filename.lower().endswith(('.xls', '.xlsx')):
            workbook = load_workbook(file_path, data_only=True)
            text = ''
            for sheet_name in workbook.sheetnames:
                sheet = workbook[sheet_name]
                sheet_text = f"Sheet: {sheet_name}\n"
                for row in sheet.iter_rows(values_only=True):
                    row_text = '\t'.join([str(cell) if cell is not None else '' for cell in row])
                    if row_text.strip():  # Only add non-empty rows
                        sheet_text += row_text + '\n'
                text += sheet_text + '\n'
                print(f"DEBUG: Sheet '{sheet_name}': {len(sheet_text)} characters")
            print(f"DEBUG: Total XLSX text extracted: {len(text)} characters")
            return text.strip()
        
        else:
            error_msg = f'Unsupported file format: {original_filename}'
            print(f"DEBUG: {error_msg}")
            return error_msg
    
    except Exception as e:
        error_msg = f'Error extracting text from {original_filename}: {str(e)}'
        print(f"DEBUG: {error_msg}")
        return error_msg

def generate_questions_from_text(text, num_questions=5):
    """Generate quiz questions from text content"""
    # Simple question generation logic
    sentences = [s.strip() for s in text.split('.') if len(s.strip()) > 20]
    questions = []
    
    import random
    selected_sentences = random.sample(sentences, min(num_questions, len(sentences)))
    
    for i, sentence in enumerate(selected_sentences):
        # Create a simple fill-in-the-blank question
        words = sentence.split()
        if len(words) > 5:
            # Remove a key word (not articles, prepositions)
            key_words = [w for w in words if len(w) > 3 and w.lower() not in ['the', 'and', 'for', 'are', 'but', 'not', 'you', 'all', 'can', 'had', 'her', 'was', 'one', 'our', 'out', 'day', 'get', 'has', 'him', 'his', 'how', 'its', 'may', 'new', 'now', 'old', 'see', 'two', 'who', 'boy', 'did', 'man', 'way']]
            
            if key_words:
                target_word = random.choice(key_words)
                question_text = sentence.replace(target_word, '______', 1)
                
                # Generate multiple choice options
                options = [target_word]
                # Add some random words as distractors
                other_words = [w for w in key_words if w != target_word]
                options.extend(random.sample(other_words, min(3, len(other_words))))
                
                # Pad with generic options if needed
                while len(options) < 4:
                    options.append(f'Option {len(options)}')
                
                # Shuffle while tracking the correct option letter
                import random as _r
                options_shuffled = options[:]
                _r.shuffle(options_shuffled)
                # Determine letter A-D for the correct answer after shuffle
                idx = options_shuffled.index(target_word)
                letter_map = {0: 'A', 1: 'B', 2: 'C', 3: 'D'}
                correct_letter = letter_map.get(idx)

                questions.append({
                    'question': f'Fill in the blank: {question_text}',
                    'type': 'mcq',
                    'option_a': options_shuffled[0],
                    'option_b': options_shuffled[1],
                    'option_c': options_shuffled[2],
                    'option_d': options_shuffled[3],
                    'correct_answer': correct_letter,
                    'points': 1
                })
    
    return questions

def generate_simple_answer(question, context=None):
    """Generate intelligent answers using Gemini API with document context"""
    try:
        # Prepare the prompt for Gemini
        if context:
            prompt = f"""You are a helpful teaching assistant. A student has asked a question about their study material. 
Please provide a clear, simple answer in easy English based on the document content provided.

Document Content:
{context[:3000]}  # Limit context to avoid token limits

Student Question: {question}

Instructions:
- Answer in simple, easy-to-understand English
- Base your answer on the document content provided
- If the question cannot be answered from the document, say so politely
- Keep the answer concise but informative
- Use examples from the document when helpful"""
        else:
            prompt = f"""You are a helpful teaching assistant. A student has asked a question but no document context is available.

Student Question: {question}

Instructions:
- Provide a helpful response in simple, easy-to-understand English
- Suggest that the student upload relevant study material for a more specific answer
- Give general guidance if possible
- Be encouraging and supportive"""

        # Call Gemini API using centralized client
        response = ask_gemini(prompt)
        
        # Check if there was an error in the response
        if response.startswith("ERROR contacting Gemini:"):
            raise Exception(response)
        
        return response.strip()
        
    except Exception as e:
        print(f"Error generating answer: {str(e)}")
        # Fallback to simple response
        if context:
            return "I can see your document, but I'm having trouble processing it right now. Please try asking your question again, or contact your teacher for help."
        else:
            return "I'd be happy to help! Please upload your study material so I can give you a better answer based on the content."

def generate_summary(text, word_count=200):
    """Generate AI-powered summary using Gemini API with specified word count"""
    try:
        if not text or len(text.strip()) < 100:
            return "Document is too short to summarize."
        
        # Validate word count
        if word_count < 50:
            word_count = 50
        elif word_count > 1000:
            word_count = 1000
        
        # Limit text length to avoid token limits
        text_to_summarize = text[:4000] if len(text) > 4000 else text
        
        # Determine summary length description based on word count
        if word_count <= 100:
            length_desc = "very brief (2-3 sentences)"
        elif word_count <= 200:
            length_desc = "concise (3-5 sentences)"
        elif word_count <= 400:
            length_desc = "moderate (1-2 paragraphs)"
        else:
            length_desc = "detailed (2-3 paragraphs)"
        
        prompt = f"""Please create a clear, well-structured summary of the following document in simple English. 
The summary should:
- Highlight the main points and key concepts
- Be easy to understand for students
- Include the most important information
- Be approximately {word_count} words long
- Be {length_desc}
- Use proper paragraphs and formatting for readability

IMPORTANT: The summary must be close to {word_count} words. Count your words carefully.

Document to summarize:
{text_to_summarize}"""

        # Call Gemini API using centralized client
        response = ask_gemini(prompt)
        
        # Check if there was an error in the response
        if response.startswith("ERROR contacting Gemini:"):
            raise Exception(response)
        
        return response.strip()
        
    except Exception as e:
        print(f"Error generating summary: {str(e)}")
        # Fallback to simple summary based on word count
        sentences = [s.strip() for s in text.split('.') if len(s.strip()) > 20]
        if len(sentences) <= 3:
            return text
        
        # Calculate how many sentences to include based on word count
        if word_count <= 100:
            num_sentences = min(3, len(sentences))
        elif word_count <= 200:
            num_sentences = min(5, len(sentences))
        else:
            num_sentences = min(8, len(sentences))
        
        # Select sentences evenly distributed throughout the text
        if len(sentences) <= num_sentences:
            summary_sentences = sentences
        else:
            step = len(sentences) // num_sentences
            summary_sentences = [sentences[i * step] for i in range(num_sentences)]
        
        return '. '.join(summary_sentences) + '.'

@app.route('/create_test_data')
def create_test_data():
    """Temporary endpoint to create test data"""
    try:
        from datetime import datetime, timedelta
        
        # Find the teacher (ID 2 - Prof. Ahmed Khan)
        teacher = Teacher.query.get(2)
        if not teacher:
            return jsonify({'error': 'Teacher with ID 2 not found!'}), 404
        
        # Find a superuser
        superuser = Superuser.query.first()
        if not superuser:
            return jsonify({'error': 'No superuser found!'}), 404
        
        # Clear existing notifications for this teacher
        existing_notifications = Notification.query.filter_by(teacher_id=teacher.id).all()
        for notif in existing_notifications:
            db.session.delete(notif)
        
        # Clear existing course assignments for this teacher
        existing_courses = CourseAssignment.query.filter_by(teacher_id=teacher.id).all()
        for course in existing_courses:
            db.session.delete(course)
        
        db.session.commit()
        
        # Create new course assignments
        courses_data = [
            {'name': 'Computer Science Fundamentals', 'session': '2024-2025', 'days_ago': 30},
            {'name': 'Data Structures and Algorithms', 'session': '2024-2025', 'days_ago': 25},
            {'name': 'Web Development', 'session': '2024-2025', 'days_ago': 20}
        ]
        
        course_objects = []
        for course_data in courses_data:
            course = CourseAssignment(
                course_name=course_data['name'],
                session=course_data['session'],
                teacher_id=teacher.id,
                superuser_id=superuser.id,
                created_at=datetime.utcnow() - timedelta(days=course_data['days_ago'])
            )
            db.session.add(course)
            course_objects.append(course)
        
        db.session.commit()
        
        # Create test notifications
        notifications_data = [
            {'message': 'New student enrolled in your course', 'course_idx': 0, 'hours_ago': 2},
            {'message': 'Assignment submission deadline approaching', 'course_idx': 1, 'hours_ago': 1},
            {'message': 'Quiz results are ready for review', 'course_idx': 0, 'minutes_ago': 30},
            {'message': 'New document uploaded by superuser', 'course_idx': 2, 'minutes_ago': 15},
            {'message': 'Course schedule updated', 'course_idx': 1, 'minutes_ago': 5}
        ]
        
        for notif_data in notifications_data:
            course = course_objects[notif_data['course_idx']]
            
            if 'hours_ago' in notif_data:
                created_at = datetime.utcnow() - timedelta(hours=notif_data['hours_ago'])
            else:
                created_at = datetime.utcnow() - timedelta(minutes=notif_data['minutes_ago'])
            
            notification = Notification(
                teacher_id=teacher.id,
                course_assignment_id=course.id,
                message=notif_data['message'],
                is_read=False,
                created_at=created_at
            )
            db.session.add(notification)
        
        db.session.commit()
        
        # Verify the data
        all_notifications = Notification.query.filter_by(teacher_id=teacher.id).all()
        
        result = {
            'success': True,
            'message': f'Successfully created {len(course_objects)} courses and {len(notifications_data)} notifications',
            'teacher': teacher.name,
            'courses': [course.course_name for course in course_objects],
            'notifications': [
                {
                    'id': notif.id,
                    'message': notif.message,
                    'course': notif.course_assignment.course_name,
                    'created_at': notif.created_at.isoformat(),
                    'is_read': notif.is_read
                }
                for notif in all_notifications
            ]
        }
        
        return jsonify(result)
        
    except Exception as e:
        import traceback
        return jsonify({
            'error': str(e),
            'traceback': traceback.format_exc()
        }), 500

@app.route('/api/teacher/change_password', methods=['POST'])
@login_required
@role_required('teacher')
def teacher_change_password():
    """Handle teacher password change requests"""
    try:
        data = request.get_json()
        current_password = data.get('current_password')
        new_password = data.get('new_password')
        
        # Validate input data
        if not all([current_password, new_password]):
            return jsonify({'success': False, 'message': 'All fields are required'}), 400
        
        # Check password length
        if len(new_password) < 8:
            return jsonify({'success': False, 'message': 'Password must be at least 8 characters long'}), 400
        
        # Verify current password using flexible checking
        if not check_password_secure(current_user.password, current_password):
            return jsonify({'success': False, 'message': 'Current password is incorrect'}), 401
        
        # Hash new password
        hashed_password = bcrypt.generate_password_hash(new_password).decode('utf-8')
        
        # Update password in database
        current_user.password = hashed_password
        current_user.plain_password = new_password  # Update plain password for superuser display
        
        db.session.commit()
        
        # Log activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='password_change',
            description=f'Teacher {current_user.name} changed password',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Password changed successfully'
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error changing password: {str(e)}'}), 500

@app.route('/api/teacher/upload_profile_picture', methods=['POST'])
@login_required
@role_required('teacher')
def teacher_upload_profile_picture():
    """Handle profile picture upload for teachers"""
    try:
        if 'profile_picture' not in request.files:
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        file = request.files['profile_picture']
        
        if file.filename == '':
            return jsonify({'success': False, 'message': 'No file selected'}), 400
        
        if not allowed_image_file(file.filename):
            return jsonify({'success': False, 'message': 'Invalid file type. Please upload an image file (PNG, JPG, JPEG, GIF, BMP, WEBP)'}), 400
        
        # Create secure filename with teacher ID prefix
        filename = secure_filename(file.filename)
        file_extension = filename.rsplit('.', 1)[1].lower()
        new_filename = f"teacher_{current_user.id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.{file_extension}"
        
        # Create profile pictures directory if it doesn't exist
        profile_pics_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'profile_pictures')
        os.makedirs(profile_pics_dir, exist_ok=True)
        
        # Save the file
        file_path = os.path.join(profile_pics_dir, new_filename)
        file.save(file_path)
        
        # Delete old profile picture if it exists
        if current_user.profile_picture:
            old_file_path = os.path.join(app.config['UPLOAD_FOLDER'], current_user.profile_picture)
            if os.path.exists(old_file_path):
                try:
                    os.remove(old_file_path)
                except OSError:
                    pass  # Continue even if old file deletion fails
        
        # Update teacher's profile picture path in database
        relative_path = f"profile_pictures/{new_filename}"
        current_user.profile_picture = relative_path
        db.session.commit()
        
        # Log the activity
        activity = ActivityLog(
            user_id=current_user.id,
            activity_type='Profile Picture Upload',
            description=f'Teacher uploaded new profile picture: {new_filename}',
            ip_address=request.remote_addr
        )
        db.session.add(activity)
        db.session.commit()
        
        return jsonify({
            'success': True,
            'message': 'Profile picture uploaded successfully',
            'profile_picture_url': f"/uploads/{relative_path}"
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error uploading profile picture: {str(e)}'}), 500


@app.route('/api/course/<int:course_id>/documents')
@login_required
@role_required('student')
def get_documents_for_course(course_id):
    """Get all documents for a specific course"""
    try:
        # Get the current student's session
        student_session = current_user.session
        
        # Find the course assignment
        course_assignment = CourseAssignment.query.filter_by(
            id=course_id,
            session=student_session
        ).first()
        
        if not course_assignment:
            return jsonify({
                'success': False,
                'message': 'Course not found or not accessible'
            }), 404
        
        # Get documents for this course
        documents = Document.query.filter_by(
            course_assignment_id=course_id,
            session=student_session
        ).all()
        
        # Format the response
        documents_list = []
        for doc in documents:
            documents_list.append({
                'id': doc.id,
                'title': doc.title,
                'original_filename': doc.original_filename,
                'filename': doc.filename
            })
        
        return jsonify({
            'success': True,
            'documents': documents_list,
            'course_name': course_assignment.course_name
        })
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error fetching documents: {str(e)}'
        }), 500


@app.route('/api/chat', methods=['POST'])
@login_required
@role_required('student')
def chat_with_document():
    """Handle chat requests with document context"""
    try:
        data = request.get_json()
        message = data.get('message', '').strip()
        document_id = data.get('document_id')
        from datetime import datetime
        
        if not message:
            return jsonify({
                'success': False,
                'message': 'Message is required'
            }), 400
        
        # If no document is selected, provide general response
        if not document_id:
            response = ask_gemini(
                f"Please answer this question in easy English: {message}"
            )
            # UC v5 structured chat response
            def build_essence(text):
                try:
                    bullets = []
                    for line in text.split('\n'):
                        l = line.strip()
                        if l.startswith('- '):
                            bullets.append(l[2:].strip())
                        elif l.startswith('* '):
                            bullets.append(l[2:].strip())
                    if bullets:
                        return bullets[:3]
                    import re
                    sentences = re.split(r'[.!?]+\s+', text)
                    sentences = [s.strip() for s in sentences if s.strip()]
                    if sentences:
                        return sentences[:3]
                except Exception:
                    pass
                preview = (text[:120] + ('…' if len(text) > 120 else ''))
                return [f"Core idea: {preview}", "Simplified clarity", "Invite deeper exploration"]

            def make_headline(msg):
                base = (msg or '').strip()
                base = (base[:60] + ('…' if len(base) > 60 else ''))
                return f"🚀 Clarity Unleashed: {base}"

            formatted_response = {
                'uc_format': True,
                'version': '5.0',
                'identity': {
                    'role': 'AI Conversationalist',
                    'style': 'charismatic-intellectual',
                    'emotion': 'dynamic',
                    'language': 'en',
                    'vibe': 'luxury-smooth'
                },
                'response': {
                    'headline': make_headline(message),
                    'context': 'Here’s a cinematic, human-grade explanation tailored to your question.',
                    'body': {
                        'format': 'rich-markdown',
                        'text': response
                    },
                    'essence': build_essence(response),
                    'mood': {
                        'color': 'confident',
                        'intensity': 'balanced'
                    },
                    'closing': '💫 Want examples, visuals, or real-world links? Just ask.'
                },
                'meta': {
                    'timestamp': datetime.utcnow().isoformat() + 'Z',
                    'source': 'Reasoned explanation',
                    'interactivity': {
                        'suggestions': [
                            'Ask a follow-up question',
                            'Request a visual example',
                            'Get a real-world application'
                        ]
                    }
                }
            }
            return jsonify({'success': True, 'message': formatted_response})
        
        # Get the document
        document = Document.query.filter_by(
            id=document_id,
            session=current_user.session
        ).first()
        
        if not document:
            return jsonify({
                'success': False,
                'message': 'Document not found or not accessible'
            }), 404
        
        # Limit document content to prevent token overflow (first 4000 characters)
        document_content = document.content[:4000] if document.content else ""
        
        if not document_content.strip():
            return jsonify({
                'success': False,
                'message': 'The selected document appears to be empty or could not be processed.',
                'not_found_in_document': True
            }), 404
        
        # Fetch recent chat history for this user and document (context-aware)
        history_entries = ChatHistory.query.filter_by(
            user_id=current_user.id,
            document_id=document_id
        ).order_by(ChatHistory.created_at.asc()).all()

        # Build compact conversation context from last N entries
        context_snippets = []
        max_entries = 8
        for entry in history_entries[-max_entries:]:
            q = entry.question.replace('\n', ' ').strip()
            # If answers are stored in UC JSON, extract plain body text for better prompt context
            try:
                import json
                parsed = json.loads(entry.answer or '')
                if isinstance(parsed, dict) and parsed.get('uc_format') is True:
                    body = (parsed.get('response') or {}).get('body') or {}
                    a_text = body.get('text') or ''
                else:
                    a_text = entry.answer or ''
            except Exception:
                a_text = entry.answer or ''
            a = (a_text.replace('\n', ' ') if isinstance(a_text, str) else str(a_text)).strip()
            context_snippets.append(f"Q: {q}\nA: {a}")
        conversation_context = "\n\n".join(context_snippets)
        # Limit size to avoid token overflow
        if len(conversation_context) > 2000:
            conversation_context = conversation_context[-2000:]

        # Create context-aware prompt combining document + past conversation
        prompt = f"""
        You are an AI assistant helping a student understand a document.
        Answer the question using ONLY the document content below. If the question refers
        to earlier parts of the conversation for this same document, use the prior Q&A context.
        If the answer is not found in the document, respond with "NOT_FOUND_IN_DOCUMENT".

        Document content:
        {document_content}

        Prior conversation for this document:
        {conversation_context if conversation_context else "(no prior conversation)"}

        Student question:
        {message}

        Instructions:
        1. Provide the answer in simple, easy English
        2. Be concise but comprehensive
        3. Only use information that is explicitly in the document
        4. If you cannot find the answer in the document, respond exactly with "NOT_FOUND_IN_DOCUMENT"
        """

        response = ask_gemini(prompt)
        
        # Check if the answer was found in the document
        if "NOT_FOUND_IN_DOCUMENT" in response:
            return jsonify({
                'success': False,
                'message': 'The question you asked is not found in the selected document.',
                'not_found_in_document': True
            }), 404
        
        # Persist chat to history with UC v5 structured answer
        try:
            import json
            new_history = ChatHistory(
                user_id=current_user.id,
                document_id=document_id,
                question=message,
                answer=json.dumps(formatted_response)
            )
            db.session.add(new_history)
            db.session.commit()
        except Exception:
            db.session.rollback()

        # UC v5 structured chat response
        def build_essence(text):
            try:
                bullets = []
                for line in text.split('\n'):
                    l = line.strip()
                    if l.startswith('- '):
                        bullets.append(l[2:].strip())
                    elif l.startswith('* '):
                        bullets.append(l[2:].strip())
                if bullets:
                    return bullets[:3]
                import re
                sentences = re.split(r'[.!?]+\s+', text)
                sentences = [s.strip() for s in sentences if s.strip()]
                if sentences:
                    return sentences[:3]
            except Exception:
                pass
            preview = (text[:120] + ('…' if len(text) > 120 else ''))
            return [f"Core idea: {preview}", "Document-grounded clarity", "Explore specifics further"]

        def make_headline(msg, doc_title=None):
            base = (msg or '').strip()
            base = (base[:60] + ('…' if len(base) > 60 else ''))
            if doc_title:
                return f"📘 Insight from {doc_title}: {base}"
            return f"🎯 Precision Answer: {base}"

        formatted_response = {
            'uc_format': True,
            'version': '5.0',
            'identity': {
                'role': 'AI Conversationalist',
                'style': 'charismatic-intellectual',
                'emotion': 'dynamic',
                'language': 'en',
                'vibe': 'luxury-smooth'
            },
            'response': {
                'headline': make_headline(message, getattr(document, 'title', None)),
                'context': 'Answer grounded strictly in the selected document’s content.',
                'body': {
                    'format': 'rich-markdown',
                    'text': response
                },
                'essence': build_essence(response),
                'mood': {
                    'color': 'calm',
                    'intensity': 'balanced'
                },
                'closing': '💫 Need a visual, summary, or real-world tie-in? I can add that.'
            },
            'meta': {
                'timestamp': datetime.utcnow().isoformat() + 'Z',
                'source': (f"Document: {document.title}" if getattr(document, 'title', None) else ''),
                'interactivity': {
                    'suggestions': [
                        'Ask a follow-up question',
                        'Request a visual example',
                        'Get a real-world application'
                    ]
                }
            }
        }

        return jsonify({'success': True, 'message': formatted_response})
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error processing chat request: {str(e)}'
        }), 500


# Chat history APIs
@app.route('/api/chat_history', methods=['GET'])
@login_required
@role_required('student')
def get_chat_history_groups():
    """Return chat history grouped by document for current student"""
    try:
        # Fetch all history for the user
        entries = ChatHistory.query.filter_by(user_id=current_user.id).order_by(ChatHistory.created_at.desc()).all()
        # Group by document_id
        groups = {}
        for e in entries:
            doc_id = e.document_id or 0
            if doc_id not in groups:
                groups[doc_id] = {'document_id': doc_id, 'count': 0, 'last_question': None, 'last_answer': None, 'last_date': None}
            groups[doc_id]['count'] += 1
            if groups[doc_id]['last_question'] is None:
                groups[doc_id]['last_question'] = e.question
                groups[doc_id]['last_answer'] = e.answer
                groups[doc_id]['last_date'] = e.created_at

        # Attach document titles
        result = []
        for doc_id, info in groups.items():
            doc_title = None
            original_filename = None
            if doc_id:
                doc = Document.query.filter_by(id=doc_id, session=getattr(current_user, 'session', None)).first()
                if doc:
                    doc_title = doc.title
                    original_filename = doc.original_filename
            result.append({
                'document_id': doc_id,
                'document_title': doc_title,
                'original_filename': original_filename,
                'count': info['count'],
                'last_question': info['last_question'],
                'last_answer': info['last_answer'],
                'last_date': info['last_date'].isoformat() if info['last_date'] else None
            })

        return jsonify({'success': True, 'history': result})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error fetching chat history: {str(e)}'}), 500


@app.route('/api/chat_history/<int:document_id>', methods=['GET'])
@login_required
@role_required('student')
def get_chat_history_for_document(document_id):
    """Return chat messages for a specific document for the current student"""
    try:
        # Validate document access if non-zero
        if document_id:
            doc = Document.query.filter_by(id=document_id, session=getattr(current_user, 'session', None)).first()
            if not doc:
                return jsonify({'success': False, 'message': 'Document not found or not accessible'}), 404

        messages = ChatHistory.query.filter_by(user_id=current_user.id, document_id=document_id).order_by(ChatHistory.created_at.asc()).all()
        out = [{'question': m.question, 'answer': m.answer, 'created_at': m.created_at.isoformat()} for m in messages]
        return jsonify({'success': True, 'messages': out})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error fetching document chat history: {str(e)}'}), 500


@app.route('/api/chat_history/<int:document_id>', methods=['DELETE'])
@login_required
@role_required('student')
def delete_chat_history_for_document(document_id):
    """Delete all chat history for a specific document for the current student"""
    try:
        # Validate document access if non-zero
        if document_id:
            doc = Document.query.filter_by(id=document_id, session=getattr(current_user, 'session', None)).first()
            if not doc:
                return jsonify({'success': False, 'message': 'Document not found or not accessible'}), 404

        # Delete all chat history for this user and document
        deleted_count = ChatHistory.query.filter_by(user_id=current_user.id, document_id=document_id).delete()
        db.session.commit()
        
        return jsonify({
            'success': True, 
            'message': f'Successfully deleted {deleted_count} chat messages',
            'deleted_count': deleted_count
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error deleting chat history: {str(e)}'}), 500


@app.route('/api/chat_history/clear_all', methods=['DELETE'])
@login_required
@role_required('student')
def clear_all_chat_history():
    """Delete all chat history for the current student"""
    try:
        # Delete all chat history for this user
        deleted_count = ChatHistory.query.filter_by(user_id=current_user.id).delete()
        db.session.commit()
        
        return jsonify({
            'success': True, 
            'message': f'Successfully cleared all chat history ({deleted_count} messages)',
            'deleted_count': deleted_count
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'message': f'Error clearing chat history: {str(e)}'}), 500


@app.route('/api/external_answer', methods=['POST'])
@login_required
@role_required('student')
def get_external_answer():
    """Get external answer for questions not found in document.
    Returns a UC v5 formatted response with clickable sources when available,
    and uses prior chat context to make follow-ups coherent.
    """
    try:
        data = request.get_json()
        question = data.get('question', '').strip()
        document_id = data.get('document_id')
        # Normalize and validate optional document association
        try:
            if document_id in (None, '', 'null'):
                document_id = None
            else:
                document_id = int(document_id)
        except Exception:
            document_id = None
        if document_id:
            # Validate access to document for current user/session; if not accessible, drop association
            doc = Document.query.filter_by(id=document_id, session=current_user.session).first()
            if not doc:
                document_id = None
        
        if not question:
            return jsonify({
                'success': False,
                'message': 'Question is required'
            }), 400
        # Pull recent chat context (across all documents) for follow-up coherence
        try:
            history_entries = ChatHistory.query.filter_by(user_id=current_user.id).order_by(ChatHistory.created_at.asc()).all()
        except Exception:
            history_entries = []

        context_snippets = []
        max_entries = 6
        for entry in history_entries[-max_entries:]:
            q = (entry.question or '').replace('\n', ' ').strip()
            a = (entry.answer or '').replace('\n', ' ').strip()
            context_snippets.append(f"Q: {q}\nA: {a}")
        conversation_context = "\n\n".join(context_snippets)
        if len(conversation_context) > 1500:
            conversation_context = conversation_context[-1500:]

        # Create prompt for external answer; request PURE JSON with answer and sources
        prompt = f"""
        You are an academic assistant. Provide a clear, student-friendly answer in easy English.
        Use reliable academic sources (books, peer-reviewed articles, reputable organizations).

        If the question is a follow-up (e.g., asks for examples), use the prior conversation context.

        Question: {question}

        Prior conversation (for coherence):
        {conversation_context if conversation_context else "(no prior context)"}

        IMPORTANT OUTPUT REQUIREMENTS:
        - Return PURE JSON ONLY. Do not include markdown outside JSON, no prose outside JSON.
        - JSON shape:
        {{
          "answer": "markdown-allowed answer text",
          "sources": [
            {{ "title": "Readable source title", "url": "https://...", "type": "book|article|paper|website" }},
            ... (2-4 items)
          ]
        }}
        - The "title" should be the article or book name only.
        - The "url" must be a direct link to the source (if available). If unknown, omit the item.
        - Keep answer concise but helpful and include a simple example if appropriate.
        """

        raw = ask_gemini(prompt)

        # Attempt to parse JSON from model output
        def try_parse_json(text):
            import json
            if not isinstance(text, str):
                return None
            try:
                return json.loads(text)
            except Exception:
                # Try to extract JSON object substring
                start = text.find('{')
                end = text.rfind('}')
                if start != -1 and end != -1 and end > start:
                    slice_txt = text[start:end+1]
                    try:
                        return json.loads(slice_txt)
                    except Exception:
                        return None
                return None

        parsed = try_parse_json(raw)

        # Normalize parsed content
        answer_text = ''
        sources = []
        if isinstance(parsed, dict):
            answer_text = str(parsed.get('answer', '')).strip()
            src_list = parsed.get('sources') or []
            if isinstance(src_list, list):
                for s in src_list:
                    try:
                        title = str((s or {}).get('title', '')).strip()
                        url = str((s or {}).get('url', '')).strip()
                        stype = str((s or {}).get('type', '')).strip()
                        if title and url and url.startswith(('http://', 'https://')):
                            sources.append({'title': title, 'url': url, 'type': stype})
                    except Exception:
                        continue
        # Fallbacks if parsing failed
        if not answer_text:
            answer_text = (raw or '').strip()
        # Build formatted UC v5 response
        from datetime import datetime
        formatted_response = {
            'uc_format': True,
            'version': '5.0',
            'identity': {
                'role': 'AI Conversationalist',
                'style': 'charismatic-intellectual',
                'emotion': 'dynamic',
                'language': 'en',
                'vibe': 'luxury-smooth'
            },
            'response': {
                'headline': f"🌐 External Insight: {question[:60] + ('…' if len(question) > 60 else '')}",
                'context': 'Answer sourced from reputable external references (outside documents).',
                'body': {
                    'format': 'rich-markdown',
                    'text': answer_text
                },
                'essence': [],
                'mood': {
                    'color': 'confident',
                    'intensity': 'balanced'
                },
                'closing': '🔗 Sources are clickable. Need more examples or a summary? Ask me.'
            },
            'meta': {
                'timestamp': datetime.utcnow().isoformat() + 'Z',
                'source': 'External academic references',
                'sources': sources,
                'interactivity': {
                    'suggestions': [
                        'Give me a real-world example',
                        'Summarize this in 5 bullet points',
                        'Show a beginner-friendly analogy'
                    ]
                }
            }
        }
        # Persist external answer to chat history (associate with document if available)
        try:
            import json
            new_history = ChatHistory(
                user_id=current_user.id,
                document_id=document_id,
                question=question,
                answer=json.dumps(formatted_response)
            )
            db.session.add(new_history)
            db.session.commit()
        except Exception:
            db.session.rollback()

        return jsonify({'success': True, 'message': formatted_response})
        
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f'Error getting external answer: {str(e)}'
        }), 500


# Error handlers for file upload issues
@app.errorhandler(413)
def too_large(e):
    """Handle file too large error"""
    return jsonify({
        'success': False, 
        'message': 'File too large. Maximum file size is 10MB.'
    }), 413

@app.errorhandler(400)
def bad_request(e):
    """Handle bad request errors"""
    return jsonify({
        'success': False, 
        'message': 'Bad request. Please check your file and try again.'
    }), 400

@app.route('/quiz')
def quiz_page():
    """Route to display the quiz page with centered and bold content"""
    return render_template('quiz.html')

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(
        debug=os.getenv('FLASK_DEBUG', '0') == '1',
        host='0.0.0.0',
        port=int(os.environ.get('PORT', 5000))
    )
