from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

# Create a presentation object
prs = Presentation()

# Slide 1: Title Slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
subtitle = slide.placeholders[1]

title.text = "Online Examination System"
subtitle.text = "A Comprehensive Django-Based Platform for Educational Assessments\n\nPresenter: [Your Name]\nDate: [Presentation Date]"

# Slide 2: Project Overview
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Project Overview'
tf = body_shape.text_frame
tf.text = 'Description: This is a web-based online examination system built using Django framework.'

p = tf.add_paragraph()
p.text = 'Purpose: Facilitate online exams for students, managed by teachers and administrators.'
p.level = 0

p = tf.add_paragraph()
p.text = 'Key Features:'
p.level = 0

p = tf.add_paragraph()
p.text = '- User roles: Admin, Teacher, Student'
p.level = 1

p = tf.add_paragraph()
p.text = '- Course and question management'
p.level = 1

p = tf.add_paragraph()
p.text = '- Exam taking and result tracking'
p.level = 1

p = tf.add_paragraph()
p.text = '- Profile management with image uploads'
p.level = 1

p = tf.add_paragraph()
p.text = 'Technology Stack:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Backend: Django 3.0.5'
p.level = 1

p = tf.add_paragraph()
p.text = '- Database: SQLite3'
p.level = 1

p = tf.add_paragraph()
p.text = '- Frontend: HTML templates with Bootstrap'
p.level = 1

p = tf.add_paragraph()
p.text = '- Email: SMTP integration for contact forms'
p.level = 1

# Slide 3: System Architecture
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'System Architecture'
tf = body_shape.text_frame
tf.text = 'Django Apps:'

p = tf.add_paragraph()
p.text = '- exam: Core functionality (courses, questions, results)'
p.level = 1

p = tf.add_paragraph()
p.text = '- teacher: Teacher management and exam creation'
p.level = 1

p = tf.add_paragraph()
p.text = '- student: Student profiles and exam participation'
p.level = 1

p = tf.add_paragraph()
p.text = '- onlinexam: Main project settings and URLs'
p.level = 1

p = tf.add_paragraph()
p.text = 'Models Overview:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Course: Name, question count, total marks'
p.level = 1

p = tf.add_paragraph()
p.text = '- Question: Multiple choice with 4 options'
p.level = 1

p = tf.add_paragraph()
p.text = '- Result: Student-exam association with marks and timestamp'
p.level = 1

p = tf.add_paragraph()
p.text = '- Teacher: User profile with salary and approval status'
p.level = 1

p = tf.add_paragraph()
p.text = '- Student: User profile with basic info'
p.level = 1

# Slide 4: User Roles and Permissions
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'User Roles and Permissions'
tf = body_shape.text_frame
tf.text = 'Admin:'

p = tf.add_paragraph()
p.text = '- Dashboard with statistics (total students, teachers, courses, questions)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Manage teachers (approve/reject, set salary, update/delete)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Manage students (view, update, delete)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Manage courses (add, view, delete)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Manage questions (add, view, delete)'
p.level = 1

p = tf.add_paragraph()
p.text = '- View student marks and results'
p.level = 1

p = tf.add_paragraph()
p.text = 'Teacher:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Create and manage exams'
p.level = 1

p = tf.add_paragraph()
p.text = '- Add questions to courses'
p.level = 1

p = tf.add_paragraph()
p.text = '- View exam results (pending approval initially)'
p.level = 1

p = tf.add_paragraph()
p.text = 'Student:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Take exams'
p.level = 1

p = tf.add_paragraph()
p.text = '- View results and marks'
p.level = 1

# Slide 5: Key Features - Course Management
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Key Features - Course Management'
tf = body_shape.text_frame
tf.text = 'Admin Functions:'

p = tf.add_paragraph()
p.text = '- Add new courses with question count and total marks'
p.level = 1

p = tf.add_paragraph()
p.text = '- View all courses'
p.level = 1

p = tf.add_paragraph()
p.text = '- Delete courses'
p.level = 1

p = tf.add_paragraph()
p.text = 'Teacher Functions:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Associate questions with courses'
p.level = 1

p = tf.add_paragraph()
p.text = 'Student Functions:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Select courses for exams'
p.level = 1

# Slide 6: Key Features - Question Management
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Key Features - Question Management'
tf = body_shape.text_frame
tf.text = 'Question Structure:'

p = tf.add_paragraph()
p.text = '- Multiple choice with 4 options'
p.level = 1

p = tf.add_paragraph()
p.text = '- Each question has marks assigned'
p.level = 1

p = tf.add_paragraph()
p.text = '- Linked to specific courses'
p.level = 1

p = tf.add_paragraph()
p.text = 'Admin Functions:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Add questions via form'
p.level = 1

p = tf.add_paragraph()
p.text = '- View questions by course'
p.level = 1

p = tf.add_paragraph()
p.text = '- Delete questions'
p.level = 1

p = tf.add_paragraph()
p.text = 'Teacher Functions:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Add questions for their courses'
p.level = 1

# Slide 7: Key Features - Exam Taking Process
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Key Features - Exam Taking Process'
tf = body_shape.text_frame
tf.text = 'Student Workflow:'

p = tf.add_paragraph()
p.text = '1. Login and access dashboard'
p.level = 1

p = tf.add_paragraph()
p.text = '2. Select exam/course'
p.level = 1

p = tf.add_paragraph()
p.text = '3. Take exam (multiple choice questions)'
p.level = 1

p = tf.add_paragraph()
p.text = '4. Submit answers'
p.level = 1

p = tf.add_paragraph()
p.text = '5. View results immediately or later'
p.level = 1

p = tf.add_paragraph()
p.text = 'Result Tracking:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Marks stored in Result model'
p.level = 1

p = tf.add_paragraph()
p.text = '- Timestamp of exam completion'
p.level = 1

# Slide 8: Key Features - User Management
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Key Features - User Management'
tf = body_shape.text_frame
tf.text = 'Teacher Approval Process:'

p = tf.add_paragraph()
p.text = '- Teachers register and wait for admin approval'
p.level = 1

p = tf.add_paragraph()
p.text = '- Admin sets salary and approves'
p.level = 1

p = tf.add_paragraph()
p.text = '- Rejected teachers are deleted'
p.level = 1

p = tf.add_paragraph()
p.text = 'Profile Management:'
p.level = 0

p = tf.add_paragraph()
p.text = '- All users can upload profile pictures'
p.level = 1

p = tf.add_paragraph()
p.text = '- Teachers have salary tracking'
p.level = 1

p = tf.add_paragraph()
p.text = 'Authentication:'
p.level = 0

p = tf.add_paragraph()
p.text = "- Django's built-in auth system"
p.level = 1

p = tf.add_paragraph()
p.text = '- Group-based permissions (TEACHER, STUDENT)'
p.level = 1

# Slide 9: Technical Implementation
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Technical Implementation'
tf = body_shape.text_frame
tf.text = 'Settings Configuration:'

p = tf.add_paragraph()
p.text = '- Email backend for contact forms'
p.level = 1

p = tf.add_paragraph()
p.text = '- Static/media file handling'
p.level = 1

p = tf.add_paragraph()
p.text = '- CSRF disabled for development'
p.level = 1

p = tf.add_paragraph()
p.text = 'URL Patterns:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Role-based redirects after login'
p.level = 1

p = tf.add_paragraph()
p.text = '- Separate URL files for each app'
p.level = 1

p = tf.add_paragraph()
p.text = 'Forms and Validation:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Custom forms for courses, questions, user profiles'
p.level = 1

p = tf.add_paragraph()
p.text = '- File upload handling for profile pictures'
p.level = 1

# Slide 10: Database Schema
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Database Schema'
tf = body_shape.text_frame
tf.text = 'Tables:'

p = tf.add_paragraph()
p.text = '- Course, Question, Result (exam app)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Teacher, Student (respective apps)'
p.level = 1

p = tf.add_paragraph()
p.text = "- Django's built-in User, Group tables"
p.level = 1

p = tf.add_paragraph()
p.text = 'Relationships:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Question -> Course (Foreign Key)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Result -> Student, Course (Foreign Keys)'
p.level = 1

p = tf.add_paragraph()
p.text = '- Teacher/Student -> User (OneToOne)'
p.level = 1

# Slide 11: Installation and Setup
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Installation and Setup'
tf = body_shape.text_frame
tf.text = 'Requirements:'

p = tf.add_paragraph()
p.text = '- Python, Django 3.0.5'
p.level = 1

p = tf.add_paragraph()
p.text = '- Additional packages: widget_tweaks'
p.level = 1

p = tf.add_paragraph()
p.text = 'Setup Steps:'
p.level = 0

p = tf.add_paragraph()
p.text = '1. Install requirements: pip install -r requirements.txt'
p.level = 1

p = tf.add_paragraph()
p.text = '2. Run migrations: python manage.py makemigrations && python manage.py migrate'
p.level = 1

p = tf.add_paragraph()
p.text = '3. Create superuser for admin'
p.level = 1

p = tf.add_paragraph()
p.text = '4. Run server: python manage.py runserver'
p.level = 1

p = tf.add_paragraph()
p.text = 'Email Configuration:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Configure Gmail SMTP in settings.py'
p.level = 1

p = tf.add_paragraph()
p.text = '- Enable less secure apps for Gmail'
p.level = 1

# Slide 12: Challenges and Solutions
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Challenges and Solutions'
tf = body_shape.text_frame
tf.text = 'Challenges:'

p = tf.add_paragraph()
p.text = '- Managing user roles and permissions'
p.level = 1

p = tf.add_paragraph()
p.text = '- Handling file uploads for profiles'
p.level = 1

p = tf.add_paragraph()
p.text = '- Email integration for contact forms'
p.level = 1

p = tf.add_paragraph()
p.text = '- Ensuring data integrity across related models'
p.level = 1

p = tf.add_paragraph()
p.text = 'Solutions:'
p.level = 0

p = tf.add_paragraph()
p.text = "- Django's group system for roles"
p.level = 1

p = tf.add_paragraph()
p.text = "- Django's file handling and media settings"
p.level = 1

p = tf.add_paragraph()
p.text = '- SMTP backend with Gmail'
p.level = 1

p = tf.add_paragraph()
p.text = '- Foreign key relationships and model validations'
p.level = 1

# Slide 13: Future Enhancements
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Future Enhancements'
tf = body_shape.text_frame
tf.text = 'Potential Improvements:'

p = tf.add_paragraph()
p.text = '- Add timer for exams'
p.level = 1

p = tf.add_paragraph()
p.text = '- Implement question randomization'
p.level = 1

p = tf.add_paragraph()
p.text = '- Add essay-type questions'
p.level = 1

p = tf.add_paragraph()
p.text = '- Integrate with LMS systems'
p.level = 1

p = tf.add_paragraph()
p.text = '- Add analytics and reporting'
p.level = 1

p = tf.add_paragraph()
p.text = '- Mobile-responsive design improvements'
p.level = 1

p = tf.add_paragraph()
p.text = 'Security Enhancements:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Enable CSRF protection'
p.level = 1

p = tf.add_paragraph()
p.text = '- Add password strength validation'
p.level = 1

p = tf.add_paragraph()
p.text = '- Implement HTTPS'
p.level = 1

# Slide 14: Conclusion
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Conclusion'
tf = body_shape.text_frame
tf.text = 'Summary: A robust online examination system demonstrating Django\'s capabilities for educational platforms.'

p = tf.add_paragraph()
p.text = 'Key Achievements:'
p.level = 0

p = tf.add_paragraph()
p.text = '- Multi-role user management'
p.level = 1

p = tf.add_paragraph()
p.text = '- Complete exam workflow'
p.level = 1

p = tf.add_paragraph()
p.text = '- Scalable architecture'
p.level = 1

p = tf.add_paragraph()
p.text = 'Learning Outcomes: Understanding of Django ORM, authentication, file handling, and web development best practices.'
p.level = 0

# Slide 15: Q&A
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Q&A'
tf = body_shape.text_frame
tf.text = 'Open for questions'

# Save the presentation
prs.save('online_examination_system_presentation.pptx')
print("Presentation created successfully: online_examination_system_presentation.pptx")
