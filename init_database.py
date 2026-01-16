import os
from app import app, db, bcrypt, User, Document, Quiz, Question, QuizResult, ChatHistory, ActivityLog, Superuser, Teacher, Student, Admin, Assignment

def init_database():
    with app.app_context():
        safe = os.getenv("SAFE_SEED", "false").lower() == "true"
        if safe:
            db.create_all()
            existing_any = (
                db.session.query(Admin).first() or
                db.session.query(Superuser).first() or
                db.session.query(Teacher).first() or
                db.session.query(Student).first()
            )
            if existing_any:
                return
        else:
            db.drop_all()
            db.create_all()
        
        # Create superusers for different departments
        superuser1 = Superuser(
            superuser_id='1',  # Custom ID for login
            name='Dr. Waqar Malik',
            password=bcrypt.generate_password_hash('waqar@123').decode('utf-8'),
            plain_password='waqar@123',
            department='Artificial Intelligence'
        )
        
        superuser2 = Superuser(
            superuser_id='2',  # Custom ID for login
            name='Dr. Nabeel Ali', 
            password=bcrypt.generate_password_hash('nabeel@123').decode('utf-8'),
            plain_password='nabeel@123',
            department='Data Science'
        )
        
        # Add superusers to database first so we can reference them
        db.session.add(superuser1)
        db.session.add(superuser2)
        db.session.commit()  # Commit to get IDs
        
        # Create admin account
        admin = Admin(
            admin_id='123',
            name='System Administrator',
            password=bcrypt.generate_password_hash('hajvery@123').decode('utf-8')
        )
        
        # Add admin to database
        db.session.add(admin)
        db.session.commit()
        
        # Create demo teachers with department-based teacher IDs
        teacher1 = Teacher(
            teacher_id='AI-T01',  # Artificial Intelligence department
            name='Prof. Ahmed Khan',
            email='ahmed.khan@university.edu',
            password=bcrypt.generate_password_hash('teacher123').decode('utf-8'),
            superuser_id=superuser1.id,  # Associate with first superuser
            plain_password='teacher123'
        )
        
        teacher2 = Teacher(
            teacher_id='AI-T02',  # Artificial Intelligence department
            name='Dr. Sarah Wilson',
            email='sarah.wilson@university.edu',
            password=bcrypt.generate_password_hash('teacher123').decode('utf-8'),
            superuser_id=superuser1.id,  # Associate with first superuser
            plain_password='teacher123'
        )
        
        teacher3 = Teacher(
            teacher_id='DA-T01',  # Data Science department
            name='Prof. Michael Brown',
            email='michael.brown@university.edu',
            password=bcrypt.generate_password_hash('teacher123').decode('utf-8'),
            superuser_id=superuser2.id,  # Associate with second superuser
            plain_password='teacher123'
        )

        # Additional teachers from documented credentials
        teacher4 = Teacher(
            teacher_id='AI-T03',
            name='Umaira Khurshid',
            email='umaira12@gmail.com',
            password=bcrypt.generate_password_hash('teacher123').decode('utf-8'),
            superuser_id=superuser1.id,
            plain_password='teacher123'
        )
        teacher5 = Teacher(
            teacher_id='AI-T04',
            name='Ammar Khalil',
            email='ammar12345',
            password=bcrypt.generate_password_hash('teacher123').decode('utf-8'),
            superuser_id=superuser1.id,
            plain_password='teacher123'
        )
        
        # Add teachers to database first so we can reference them
        db.session.add(teacher1)
        db.session.add(teacher2)
        db.session.add(teacher3)
        db.session.add(teacher4)
        db.session.add(teacher5)
        db.session.commit()  # Commit to get IDs
        
        # Create demo students
        students_data = [
            ('Ali Hassan', 'STU001', 'CS2021001'),
            ('Fatima Ahmed', 'STU002', 'MT2021002'),
            ('Omar Khan', 'STU003', 'PH2021003'),
            ('Aisha Malik', 'STU004', 'CS2021004'),
            ('Hassan Ali', 'STU005', 'MT2021005')
        ]
        
        students = []
        for i, (name, student_id, roll_no) in enumerate(students_data):
            # Assign students to different superusers and teachers
            superuser_id = superuser1.id if i < 3 else superuser2.id
            teacher_id = teacher1.id if i < 2 else (teacher2.id if i < 4 else teacher3.id)
            
            student = Student(
                name=name,
                student_id=student_id,
                roll_no=roll_no,
                password=bcrypt.generate_password_hash('student123').decode('utf-8'),
                session='2021-2025',
                superuser_id=superuser_id,
                teacher_id=teacher_id,
                plain_password='student123'
            )
            students.append(student)

        # Additional student from documented credentials
        student_ai01 = Student(
            name='Amman Ali',
            student_id='AI-01',
            roll_no='31',
            password=bcrypt.generate_password_hash('student123').decode('utf-8'),
            session='2021-2025',
            superuser_id=superuser1.id,
            teacher_id=teacher1.id,
            plain_password='student123'
        )
        students.append(student_ai01)
        
        # Add students to database
        for student in students:
            db.session.add(student)
        
        # Commit changes
        db.session.commit()
        
        print("Database initialized successfully!")
        print("\nAdmin account created:")
        print("System Administrator - ID: 123, Password: hajvery@123")
        print("\nSuperuser accounts created:")
        print("1. Dr. Waqar Malik (Artificial Intelligence) - ID: 1, Password: waqar@123")
        print("2. Dr. Nabeel Ali (Data Science) - ID: 2, Password: nabeel@123")
        
        print("\nTeacher accounts created:")
        print("1. Prof. Ahmed Khan (Teacher ID: AI-T01) - Password: teacher123")
        print("2. Dr. Sarah Wilson (Teacher ID: AI-T02) - Password: teacher123")
        print("3. Prof. Michael Brown (Teacher ID: DA-T01) - Password: teacher123")
        print("4. Umaira Khurshid (Teacher ID: AI-T03) - Password: teacher123")
        print("5. Ammar Khalil (Teacher ID: AI-T04) - Password: teacher123")
        
        print("\nStudent accounts created:")
        for i, (name, student_id, roll_no) in enumerate(students_data, 5):
            print(f"{i-4}. {name} (Student ID: {student_id}, Roll: {roll_no}) - ID: {i}, Password: student123")
        print("Additional: Amman Ali (Student ID: AI-01, Roll: 31) - Password: student123")

if __name__ == '__main__':
    init_database()
