# Virtual Teaching Assistant - Login Credentials

## Overview
This document contains the valid login credentials for the Virtual Teaching Assistant system. All passwords are case-sensitive.

<h2 style="background-color: #007bff; color: white; padding: 10px; border-radius: 5px; margin: 10px 0;">Superuser Accounts</h2>
| User ID | Password | Name | Department |
|---------|----------|------|------------|
| 1 | waqar@123 | Dr. Waqar Malik | Artificial Intelligence |
| 2 | nabeel@123 | Dr. Nabeel Ali | Data Science |

## Teacher Accounts
| Teacher ID | Password | Name | Email | Department |
|------------|----------|------|-------|------------|
| AI-T01 | teacher123 | Prof. Ahmed Khan | ahmed.khan@university.edu | Artificial Intelligence |
| AI-T02 | teacher123 | Dr. Sarah Wilson | sarah.wilson@university.edu | Artificial Intelligence |
| DA-T01 | teacher123 | Prof. Michael Brown | michael.brown@university.edu | Data Science |
| AI-T03 | teacher123 | Umaira Khurshid | umaira12@gmail.com | Artificial Intelligence |
| AI-T04 | teacher123 | Ammar Khalil | ammar12345 | Artificial Intelligence |

## Student Accounts
| Student ID | Password | Name | Roll No | Session |
|------------|----------|------|---------|---------|
| STU004 | student123 | Aisha Malik | CS2021004 | 2021-2025 |
| STU005 | student123 | Hassan Ali | MT2021005 | 2021-2025 |
| AI-01 | student123 | Amman Ali | 31 | 2021-2025 |

## Verified Login Credentials
**AI-01 Student Account**:
- **User ID**: `AI-01`
- **Password**: `student123`
- **Status**: ✅ Password updated to standard format

## Login Instructions
1. Navigate to the login page at `http://localhost:5000/login`
2. Enter the User ID (not the name) in the "User ID" field
3. Enter the corresponding password
4. Click "Login"

## Dashboard Redirects
- **Superusers**: Redirected to `/superuser_dashboard`
- **Teachers**: Redirected to `/teacher_dashboard`
- **Students**: Redirected to `/student_dashboard`

## Troubleshooting
- Ensure the Flask application is running on `localhost:5000`
- Check that the database file exists at `instance/virtual_teaching_assistant.db`
- Verify that all required dependencies are installed
- If login fails, check the server console for error messages

## Security Notes
- All passwords are hashed using bcrypt
- Plain text passwords are stored in the database for demonstration purposes only
- In production, plain text passwords should never be stored

---
*Last updated: Based on database state as of the current session*