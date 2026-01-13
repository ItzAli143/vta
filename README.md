# Virtual Teaching Smart Assistant

An advanced-level Virtual Teaching Smart Assistant system built with Flask that provides comprehensive management for superusers, teachers, and students with AI-powered features.

## Features

### 🔐 Superuser Management
- Secure login with database-stored credentials
- Add and manage teachers
- Monitor all system activities
- View comprehensive statistics and analytics
- Track user activities across the platform

### 👨‍🏫 Teacher Management
- Individual teacher dashboards
- Add and manage students
- Upload documents and automatically generate quizzes
- View student performance and quiz results
- Monitor student progress

### 👨‍🎓 Student Management
- Personal student dashboards
- AI-powered chatbot for document Q&A
- Document upload and summarization
- Take quizzes and view results
- Interactive learning experience

### 🤖 AI Features
- Document-based chatbot with simple language responses
- Automatic quiz generation from uploaded documents
- Document summarization
- Intelligent question answering

## Technology Stack

- **Backend**: Flask (Python)
- **Database**: SQLAlchemy with SQLite
- **Frontend**: HTML5, CSS3, JavaScript, Bootstrap 5
- **Authentication**: Flask-Login with Bcrypt
- **File Processing**: PyPDF2, python-docx
- **UI Framework**: Bootstrap 5 with Font Awesome icons

## Installation

### Prerequisites
- Python 3.7 or higher
- pip (Python package installer)

### Setup Instructions

1. **Clone or download the project**
   ```bash
   cd "d:\Virtual Tea"
   ```

2. **Create a virtual environment (recommended)**
   ```bash
   python -m venv venv
   
   # On Windows
   venv\Scripts\activate
   
   # On macOS/Linux
   source venv/bin/activate
   ```

3. **Install required dependencies**
   ```bash
   pip install -r requirements.txt
   ```

4. **Initialize the database**
   ```bash
   python app.py
   ```
   The application will automatically create the database and a default superuser on first run.

5. **Access the application**
   Open your web browser and navigate to: `http://localhost:5000`

## Default Credentials

### Superuser
- **User ID**: 1, **Password**: waqar@123 (Dr. Waqar Malik - Artificial Intelligence)
- **User ID**: 2, **Password**: nabeel@123 (Dr. Nabeel Ali - Data Science)

### Demo Teacher (if created)
- **Email**: teacher@example.com
- **Password**: teacher123
- **Role**: Teacher

### Demo Student (if created)
- **Roll Number**: STU001
- **Password**: student123
- **Role**: Student

## Usage Guide

### For Superusers
1. Login with superuser credentials
2. Access the superuser dashboard
3. Add teachers using the "Add Teacher" button
4. Monitor system activities in the Activities tab
5. View system statistics and user management

### For Teachers
1. Login with teacher credentials (provided by superuser)
2. Access the teacher dashboard
3. Add students using the "Add Student" button
4. Upload documents and generate quizzes
5. Monitor student performance and quiz results

### For Students
1. Login with student credentials (provided by teacher)
2. Access the student dashboard
3. Upload documents for AI assistance
4. Use the chatbot to ask questions about uploaded documents
5. Take assigned quizzes and view results
6. Generate document summaries

## File Structure

```
Virtual Tea/
├── app.py                 # Main Flask application
├── models.py              # Database models
├── requirements.txt       # Python dependencies
├── README.md             # Project documentation
├── static/
│   └── css/
│       └── style.css     # Custom CSS styles
├── templates/
│   ├── base.html         # Base template
│   ├── index.html        # Landing page
│   ├── login.html        # Login page
│   ├── superuser_dashboard.html
│   ├── teacher_dashboard.html
│   └── student_dashboard.html
└── uploads/              # Document uploads (created automatically)
```

## API Endpoints

### Authentication
- `POST /login` - User login
- `GET /logout` - User logout

### Superuser APIs
- `POST /add_teacher` - Add new teacher
- `GET /api/superuser/teachers` - Get all teachers
- `GET /api/superuser/activities` - Get system activities
- `GET /api/superuser/statistics` - Get system statistics
- `GET /api/superuser/user-activity/<user_id>` - Get user-specific activities

### Teacher APIs
- `POST /add_student` - Add new student
- `POST /upload_document` - Upload document and generate quiz
- `GET /api/teacher/students` - Get teacher's students
- `GET /api/teacher/quiz-results` - Get quiz results

### Student APIs
- `POST /student_upload_document` - Upload document
- `POST /chat` - Chat with AI assistant
- `POST /summarize_document` - Generate document summary
- `POST /take_quiz` - Get quiz questions
- `POST /submit_quiz` - Submit quiz answers

## Features in Detail

### AI Chatbot
- Upload PDF, DOC, DOCX, or TXT files
- Ask questions about the uploaded content
- Receive simple, easy-to-understand answers
- Context-aware responses based on document content

### Quiz Generation
- Automatic question generation from uploaded documents
- Multiple-choice questions with 4 options each
- Configurable number of questions (5, 10, 15, or 20)
- Auto-grading with immediate results

### Document Summarization
- Generate concise summaries of uploaded documents
- Extract key points and main ideas
- Present information in student-friendly language

### Activity Monitoring
- Track all user actions (login, document upload, quiz attempts)
- IP address logging for security
- Comprehensive activity history
- Real-time statistics and analytics

## Security Features

- Password hashing with Bcrypt
- Role-based access control
- Session management with Flask-Login
- File upload validation
- SQL injection prevention with SQLAlchemy ORM
- Activity logging for audit trails

## Customization

### Adding New Features
1. Define new routes in `app.py`
2. Create corresponding templates in `templates/`
3. Add database models in `models.py` if needed
4. Update CSS in `static/css/style.css` for styling

### Modifying AI Responses
- Update the `generate_simple_answer()` function in `app.py`
- Customize the response format and language style
- Add more sophisticated NLP processing if needed

## Troubleshooting

### Common Issues

1. **Database errors**
   - Delete the existing database file and restart the application
   - Check file permissions in the project directory

2. **File upload issues**
   - Ensure the `uploads/` directory exists and is writable
   - Check file size limits and supported formats

3. **Login problems**
   - Verify credentials are correct
   - Check if the user exists in the database
   - Clear browser cookies and try again

4. **AI features not working**
   - Ensure all required packages are installed
   - Check document format compatibility
   - Verify file upload was successful

### Getting Help

If you encounter issues:
1. Check the console output for error messages
2. Verify all dependencies are installed correctly
3. Ensure Python version compatibility
4. Check file permissions and directory structure

## Contributing

To contribute to this project:
1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## License

This project is open source and available under the MIT License.

## Support

For support and questions, please refer to the documentation or create an issue in the project repository.

---

**Virtual Teaching Smart Assistant** - Empowering education through intelligent technology.