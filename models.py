from flask_login import UserMixin
from datetime import datetime

def create_models(db):
    class User(UserMixin, db.Model):
        id = db.Column(db.Integer, primary_key=True)
        email = db.Column(db.String(120), unique=True, nullable=False)
        password_hash = db.Column(db.String(128), nullable=False)
        role = db.Column(db.String(20), nullable=False)  # 'superuser', 'teacher', 'student'
        name = db.Column(db.String(100), nullable=True)
        roll_number = db.Column(db.String(50), nullable=True)  # For students
        teacher_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)  # For students
        
        # Additional fields for better organization
        department = db.Column(db.String(100), nullable=True)  # For superuser and teachers
        course = db.Column(db.String(100), nullable=True)  # For teachers - what they teach
        semester = db.Column(db.String(20), nullable=True)  # For teachers and students
        
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        students = db.relationship('User', backref=db.backref('teacher', remote_side=[id]), 
                                 overlaps="assigned_teacher")
        documents = db.relationship('Document', backref='uploader', lazy=True, foreign_keys='Document.uploaded_by')
        quizzes = db.relationship('Quiz', backref='creator', lazy=True, foreign_keys='Quiz.created_by')
        quiz_results = db.relationship('QuizResult', backref='student', lazy=True)
        chat_history = db.relationship('ChatHistory', backref='user', lazy=True)
        activities = db.relationship('ActivityLog', backref='user', lazy=True)
        
        def __repr__(self):
            return f"User('{self.name}', '{self.email}', '{self.role}')"
    
    class Document(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        filename = db.Column(db.String(255), nullable=False)
        original_filename = db.Column(db.String(255), nullable=False)
        file_path = db.Column(db.String(500), nullable=False)
        content = db.Column(db.Text, nullable=True)
        title = db.Column(db.String(255), nullable=True)  # Document title entered by teacher
        summary = db.Column(db.Text, nullable=True)  # Generated document summary
        uploaded_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=True)  # Link to session/course
        session = db.Column(db.String(20), nullable=True)  # Store session for easy filtering
        uploaded_at = db.Column(db.DateTime, default=datetime.utcnow)
        shared_with_students = db.Column(db.Boolean, default=False, nullable=False)
        
        # Relationships
        quizzes = db.relationship('Quiz', backref='document', lazy=True)
        chat_history = db.relationship('ChatHistory', backref='document', lazy=True)
        course_assignment = db.relationship('CourseAssignment', backref='documents')
        
        def __repr__(self):
            return f"Document('{self.original_filename}', '{self.uploaded_at}')"
    
    class Quiz(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        title = db.Column(db.String(200), nullable=False)
        document_id = db.Column(db.Integer, db.ForeignKey('document.id'), nullable=True)  # Made nullable for multiple documents
        document_ids = db.Column(db.Text, nullable=True)  # JSON string of document IDs for multiple documents
        created_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=True)
        session = db.Column(db.String(20), nullable=True)  # e.g., "2021-2025"
        course_name = db.Column(db.String(200), nullable=True)  # Store course name for easy access
        questions_count = db.Column(db.Integer, nullable=False, default=10)  # Number of questions
        marks = db.Column(db.Integer, nullable=False, default=10)  # Total marks for the quiz
        due_date = db.Column(db.DateTime, nullable=True)  # Quiz due date
        custom_instructions = db.Column(db.Text, nullable=True)  # Custom instructions for generation
        quiz_type = db.Column(db.String(20), nullable=False, default='mcq')  # 'mcq' or 'theoretical'
        content = db.Column(db.Text, nullable=True)  # Generated quiz content
        shared_with_students = db.Column(db.Boolean, default=False, nullable=False)  # Toggle for sharing
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        questions = db.relationship('Question', backref='quiz', lazy=True, cascade='all, delete-orphan')
        results = db.relationship('QuizResult', backref='quiz', lazy=True)
        course_assignment = db.relationship('CourseAssignment', backref='quizzes')
        
        def __repr__(self):
            return f"Quiz('{self.title}', '{self.quiz_type}', '{self.created_at}')"

    class QuizAccessSetting(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        quiz_id = db.Column(db.Integer, db.ForeignKey('quiz.id'), nullable=False, unique=True)
        time_limit_minutes = db.Column(db.Integer, nullable=False)
        require_fullscreen = db.Column(db.Boolean, default=True, nullable=False)
        shared_at = db.Column(db.DateTime, default=datetime.utcnow)
        quiz = db.relationship('Quiz', backref=db.backref('access_setting', uselist=False))
        def __repr__(self):
            return f"QuizAccessSetting(Quiz: {self.quiz_id}, TimeLimit: {self.time_limit_minutes}m)"
    
    class Question(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        quiz_id = db.Column(db.Integer, db.ForeignKey('quiz.id'), nullable=False)
        question_text = db.Column(db.Text, nullable=False)
        question_type = db.Column(db.String(20), nullable=False, default='mcq')  # 'mcq' or 'theoretical'
        option_a = db.Column(db.String(500), nullable=True)  # Made nullable for theoretical questions
        option_b = db.Column(db.String(500), nullable=True)  # Made nullable for theoretical questions
        option_c = db.Column(db.String(500), nullable=True)  # Made nullable for theoretical questions
        option_d = db.Column(db.String(500), nullable=True)  # Made nullable for theoretical questions
        correct_answer = db.Column(db.String(1), nullable=True)  # 'A', 'B', 'C', or 'D' for MCQs, null for theoretical
        points = db.Column(db.Integer, nullable=False, default=1)  # Points for this question
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        def __repr__(self):
            return f"Question('{self.question_text[:50]}...', '{self.question_type}')"
    
    class QuizResult(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        quiz_id = db.Column(db.Integer, db.ForeignKey('quiz.id'), nullable=False)
        student_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
        score = db.Column(db.Integer, nullable=False)
        total_questions = db.Column(db.Integer, nullable=False)
        answers = db.Column(db.Text, nullable=True)  # JSON string of answers
        completed_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        def __repr__(self):
            return f"QuizResult(Student: {self.student_id}, Quiz: {self.quiz_id}, Score: {self.score}/{self.total_questions})"
    
    class ChatHistory(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
        document_id = db.Column(db.Integer, db.ForeignKey('document.id'), nullable=True)
        question = db.Column(db.Text, nullable=False)
        answer = db.Column(db.Text, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        def __repr__(self):
            return f"ChatHistory(User: {self.user_id}, '{self.question[:30]}...')"
    
    class ActivityLog(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
        activity_type = db.Column(db.String(50), nullable=False)  # 'login', 'upload', 'quiz_attempt', etc.
        description = db.Column(db.Text, nullable=False)
        ip_address = db.Column(db.String(45), nullable=True)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        def __repr__(self):
            return f"ActivityLog(User: {self.user_id}, Action: '{self.activity_type}', Time: {self.created_at})"
    
    class Superuser(UserMixin, db.Model):
        id = db.Column(db.Integer, primary_key=True)
        superuser_id = db.Column(db.String(20), unique=True, nullable=False, index=True)  # Custom ID like HD-01
        name = db.Column(db.String(100), nullable=False)
        password = db.Column(db.String(128), nullable=False)
        plain_password = db.Column(db.String(128), nullable=True)
        department = db.Column(db.String(100), nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        teachers = db.relationship('Teacher', backref='superuser', lazy=True)
        
        def get_id(self):
            return f"su_{self.id}"
        
        @property
        def role(self):
            return 'superuser'
        
        def __repr__(self):
            return f"Superuser('{self.superuser_id}', '{self.name}', '{self.department}')"

    class Teacher(UserMixin, db.Model):
        id = db.Column(db.Integer, primary_key=True)
        teacher_id = db.Column(db.String(20), unique=True, nullable=False, index=True)  # Department-based ID for login
        name = db.Column(db.String(100), nullable=False, index=True)
        email = db.Column(db.String(120), unique=True, nullable=False, index=True)
        password = db.Column(db.String(128), nullable=False)
        plain_password = db.Column(db.String(128), nullable=True)  # Store plain text password for superuser display
        superuser_id = db.Column(db.Integer, db.ForeignKey('superuser.id'), nullable=False, index=True)
        profile_picture = db.Column(db.String(255), nullable=True)  # Path to profile picture file
        challan_path = db.Column(db.String(255), nullable=True)  # Path to uploaded challan file
        is_verified = db.Column(db.Boolean, default=False, nullable=False)  # Verification status
        challan_upload_date = db.Column(db.DateTime, nullable=True)  # When challan was uploaded
        created_at = db.Column(db.DateTime, default=datetime.utcnow, index=True)
        
        # Relationships for isolated teacher functionality
        students = db.relationship('User', lazy=True, 
                                 primaryjoin='Teacher.id == User.teacher_id', 
                                 foreign_keys='User.teacher_id',
                                 overlaps="students,teacher")
        superuser_students = db.relationship('Student', backref='superuser_teacher', lazy=True,
                                           primaryjoin='Teacher.id == Student.teacher_id',
                                           foreign_keys='Student.teacher_id')
        documents = db.relationship('Document', backref='teacher_uploader', lazy=True,
                                  primaryjoin='Teacher.id == Document.teacher_id',
                                  foreign_keys='Document.teacher_id')
        quizzes = db.relationship('Quiz', backref='teacher_creator', lazy=True,
                                primaryjoin='Teacher.id == Quiz.teacher_id',
                                foreign_keys='Quiz.teacher_id')
        
        def get_id(self):
            return f"teacher_{self.id}"
        
        @property
        def role(self):
            return 'teacher'
        
        @property
        def department(self):
            return self.superuser.department
        
        def __repr__(self):
            return f"Teacher('{self.name}', '{self.email}')"

    class Student(UserMixin, db.Model):
        id = db.Column(db.Integer, primary_key=True)
        student_id = db.Column(db.String(20), unique=True, nullable=False, index=True)  # Auto-generated unique ID
        name = db.Column(db.String(100), nullable=False, index=True)
        roll_no = db.Column(db.String(50), nullable=False, index=True)
        password = db.Column(db.String(128), nullable=False)
        plain_password = db.Column(db.String(128), nullable=True)  # Store plain text password for superuser display
        session = db.Column(db.String(20), nullable=False, index=True)  # e.g., "2021-2025"
        superuser_id = db.Column(db.Integer, db.ForeignKey('superuser.id'), nullable=False, index=True)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True, index=True)  # Optional teacher assignment
        profile_picture = db.Column(db.String(255), nullable=True)  # Path to profile picture file
        challan_path = db.Column(db.String(255), nullable=True)  # Path to uploaded challan file
        is_verified = db.Column(db.Boolean, default=False, nullable=False)  # Challan verification status
        challan_upload_date = db.Column(db.DateTime, nullable=True)  # Date when challan was uploaded
        created_at = db.Column(db.DateTime, default=datetime.utcnow, index=True)
        
        # Relationships
        quiz_results = db.relationship('StudentQuizResult', backref='student', lazy=True)
        superuser = db.relationship('Superuser', backref='students', lazy=True)
        
        def get_id(self):
            return f"student_{self.id}"
        
        @property
        def role(self):
            return 'student'
        
        @property
        def quiz_taken_count(self):
            return len(self.quiz_results)
        
        def __repr__(self):
            return f"Student('{self.name}', '{self.student_id}', '{self.session}')"

    class StudentQuizResult(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
        quiz_id = db.Column(db.Integer, db.ForeignKey('quiz.id'), nullable=False)
        score = db.Column(db.Integer, nullable=False)
        total_questions = db.Column(db.Integer, nullable=False)
        answers = db.Column(db.Text, nullable=True)  # JSON string of answers
        completed_at = db.Column(db.DateTime, default=datetime.utcnow)
        # Relationships (no schema change)
        quiz = db.relationship('Quiz', backref='student_results')
        
        @property
        def submitted_at(self):
            return self.completed_at
        
        def __repr__(self):
            return f"StudentQuizResult(Student: {self.student_id}, Quiz: {self.quiz_id}, Score: {self.score}/{self.total_questions})"

    class CourseAssignment(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        course_name = db.Column(db.String(200), nullable=False)
        session = db.Column(db.String(20), nullable=False)  # e.g., "2021-2025"
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        superuser_id = db.Column(db.Integer, db.ForeignKey('superuser.id'), nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        teacher = db.relationship('Teacher', backref='course_assignments')
        superuser = db.relationship('Superuser', backref='course_assignments')
        student_assignments = db.relationship('CourseStudentAssignment', backref='course_assignment', cascade='all, delete-orphan')
        
        def __repr__(self):
            return f"CourseAssignment('{self.course_name}', '{self.session}', Teacher: {self.teacher_id})"

    class CourseStudentAssignment(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=False)
        student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
        assigned_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        student = db.relationship('Student', backref='course_student_assignments')
        
        def __repr__(self):
            return f"CourseStudentAssignment(Course: {self.course_assignment_id}, Student: {self.student_id})"

    class Notification(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=False)
        message = db.Column(db.Text, nullable=False)
        is_read = db.Column(db.Boolean, default=False, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        read_at = db.Column(db.DateTime, nullable=True)
        
        # Relationships
        teacher = db.relationship('Teacher', backref='notifications')
        course_assignment = db.relationship('CourseAssignment', backref='notifications')
        
        def __repr__(self):
            return f"Notification(Teacher: {self.teacher_id}, Course: {self.course_assignment_id}, Read: {self.is_read})"

    class StudentNotification(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=True)
        message = db.Column(db.Text, nullable=False)
        is_read = db.Column(db.Boolean, default=False, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        read_at = db.Column(db.DateTime, nullable=True)
        student = db.relationship('Student', backref='notifications')
        course_assignment = db.relationship('CourseAssignment')
        def __repr__(self):
            return f"StudentNotification(Student: {self.student_id}, Course: {self.course_assignment_id}, Read: {self.is_read})"

    class Announcement(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        title = db.Column(db.String(255), nullable=True)
        content = db.Column(db.Text, nullable=False)
        department = db.Column(db.String(100), nullable=True)
        hod_name = db.Column(db.String(100), nullable=True)
        created_by = db.Column(db.Integer, db.ForeignKey('superuser.id'), nullable=False)
        target = db.Column(db.String(20), nullable=False)  # 'teachers', 'students', 'all'
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        superuser = db.relationship('Superuser', backref='announcements')
        def __repr__(self):
            return f"Announcement('{self.title}', Target: {self.target}, Dept: {self.department})"

    class AnnouncementDelivery(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        announcement_id = db.Column(db.Integer, db.ForeignKey('announcement.id'), nullable=False)
        recipient_type = db.Column(db.String(20), nullable=False)  # 'teacher' or 'student'
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True)
        student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=True)
        is_read = db.Column(db.Boolean, default=False, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        read_at = db.Column(db.DateTime, nullable=True)
        announcement = db.relationship('Announcement', backref=db.backref('deliveries', cascade='all, delete-orphan'))
        teacher = db.relationship('Teacher', backref='announcement_deliveries')
        student = db.relationship('Student', backref='announcement_deliveries')
        def __repr__(self):
            return f"AnnouncementDelivery(Ann: {self.announcement_id}, To: {self.recipient_type}, Read: {self.is_read})"

    class Assignment(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        title = db.Column(db.String(255), nullable=False)
        content = db.Column(db.Text, nullable=False)  # Generated assignment content
        marks = db.Column(db.Integer, nullable=False)  # Total marks for the assignment
        due_date = db.Column(db.DateTime, nullable=False)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        course_assignment_id = db.Column(db.Integer, db.ForeignKey('course_assignment.id'), nullable=False)
        session = db.Column(db.String(20), nullable=False)  # e.g., "2021-2025"
        course_name = db.Column(db.String(200), nullable=False)  # Store course name for easy access
        document_ids = db.Column(db.Text, nullable=False)  # JSON string of document IDs used for generation
        shared_with_students = db.Column(db.Boolean, default=False, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        teacher = db.relationship('Teacher', backref='assignments')
        course_assignment = db.relationship('CourseAssignment', backref='assignments')
        
        def __repr__(self):
            return f"Assignment('{self.title}', Teacher: {self.teacher_id}, Course: {self.course_name})"

    class Admin(UserMixin, db.Model):
        id = db.Column(db.Integer, primary_key=True)
        admin_id = db.Column(db.String(50), unique=True, nullable=False)  # Custom admin ID
        name = db.Column(db.String(100), nullable=False)
        password = db.Column(db.String(255), nullable=False)  # Hashed password
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        def get_id(self):
            return str(self.id)
        
        @property
        def role(self):
            return 'admin'
        
        def __repr__(self):
            return f"Admin('{self.name}', ID: '{self.admin_id}')"

    class AssignmentSubmission(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        assignment_id = db.Column(db.Integer, db.ForeignKey('assignment.id'), nullable=False)
        student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
        filename = db.Column(db.String(255), nullable=False)
        original_filename = db.Column(db.String(255), nullable=False)
        file_path = db.Column(db.String(500), nullable=False)
        student_comment = db.Column(db.Text, nullable=True)  # Field for student comments
        is_verified = db.Column(db.Boolean, default=False, nullable=False)  # Verification status
        verified_at = db.Column(db.DateTime, nullable=True)  # When assignment was verified
        verified_by = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True)  # Who verified it
        # Auto grading fields
        is_auto_graded = db.Column(db.Boolean, default=False, nullable=False)  # Auto grading status
        auto_grade_score = db.Column(db.Float, nullable=True)  # Auto graded score
        auto_grade_feedback = db.Column(db.Text, nullable=True)  # Auto grading feedback
        auto_graded_at = db.Column(db.DateTime, nullable=True)  # When auto grading was completed
        auto_graded_by = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=True)  # Who initiated auto grading
        submitted_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        assignment = db.relationship('Assignment', backref=db.backref('submissions', cascade='all, delete-orphan'))
        student = db.relationship('Student', backref='assignment_submissions')
        comments = db.relationship('AssignmentComment', backref='submission', cascade='all, delete-orphan')
        verifier = db.relationship('Teacher', backref='verified_submissions', foreign_keys=[verified_by])
        auto_grader = db.relationship('Teacher', backref='auto_graded_submissions', foreign_keys=[auto_graded_by])
        
        def __repr__(self):
            return f"AssignmentSubmission(Assignment: {self.assignment_id}, Student: {self.student_id}, File: '{self.original_filename}')"

    class AssignmentComment(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        submission_id = db.Column(db.Integer, db.ForeignKey('assignment_submission.id'), nullable=False)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        comment_text = db.Column(db.Text, nullable=False)
        comment_seen = db.Column(db.Boolean, default=False, nullable=False)  # Track if student has seen the comment
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        
        # Relationships
        teacher = db.relationship('Teacher', backref='assignment_comments')
        
        def __repr__(self):
            return f"AssignmentComment(Submission: {self.submission_id}, Teacher: {self.teacher_id}, Comment: '{self.comment_text[:50]}...')"

    class AssignmentSolution(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        assignment_id = db.Column(db.Integer, db.ForeignKey('assignment.id'), nullable=False)
        title = db.Column(db.String(255), nullable=False)
        content = db.Column(db.Text, nullable=False)  # Generated solution content
        file_path = db.Column(db.String(500), nullable=True)  # Path to generated PDF file
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        shared_with_students = db.Column(db.Boolean, default=False, nullable=False)  # Whether solution is shared with students
        generated_at = db.Column(db.DateTime, default=datetime.utcnow)
        shared_at = db.Column(db.DateTime, nullable=True)  # When solution was shared with students
        
        # Relationships
        assignment = db.relationship('Assignment', backref=db.backref('solutions', cascade='all, delete-orphan'))
        teacher = db.relationship('Teacher', backref='assignment_solutions')
        
        def __repr__(self):
            return f"AssignmentSolution(Assignment: {self.assignment_id}, Teacher: {self.teacher_id}, Title: '{self.title}')"

    class CopiedAssignment(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
        session = db.Column(db.String(20), nullable=False)
        assignment_id = db.Column(db.Integer, db.ForeignKey('assignment.id'), nullable=False)
        submission_id_a = db.Column(db.Integer, db.ForeignKey('assignment_submission.id'), nullable=False)
        submission_id_b = db.Column(db.Integer, db.ForeignKey('assignment_submission.id'), nullable=False)
        similarity_percentage = db.Column(db.Float, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)

        teacher = db.relationship('Teacher')
        assignment = db.relationship('Assignment')
        submission_a = db.relationship('AssignmentSubmission', foreign_keys=[submission_id_a])
        submission_b = db.relationship('AssignmentSubmission', foreign_keys=[submission_id_b])

        def __repr__(self):
            return f"CopiedAssignment(Assignment: {self.assignment_id}, A: {self.submission_id_a}, B: {self.submission_id_b}, Similarity: {self.similarity_percentage})"

    class AIQuizFeedback(db.Model):
        id = db.Column(db.Integer, primary_key=True)
        result_id = db.Column(db.Integer, db.ForeignKey('student_quiz_result.id'), nullable=False, unique=True)
        feedback_html = db.Column(db.Text, nullable=False)
        created_at = db.Column(db.DateTime, default=datetime.utcnow)
        result = db.relationship('StudentQuizResult', backref=db.backref('ai_quiz_feedback', uselist=False))

    return User, Document, Quiz, Question, QuizResult, ChatHistory, ActivityLog, Superuser, Teacher, Student, StudentQuizResult, CourseAssignment, CourseStudentAssignment, Notification, StudentNotification, Announcement, AnnouncementDelivery, Assignment, Admin, AssignmentSubmission, AssignmentComment, AssignmentSolution, CopiedAssignment, QuizAccessSetting, AIQuizFeedback
