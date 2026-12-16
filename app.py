import os
import re
import uuid
import glob
import shutil
import unicodedata
import requests
from supabase import create_client
ALLOWED_ATTENDANCE_EXTENSIONS = {'png', 'jpg', 'jpeg'}
from difflib import SequenceMatcher
from io import BytesIO
from datetime import date, datetime

from flask import (
    Flask, render_template, request, redirect,
    url_for, flash, send_from_directory, send_file, session
)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user,
    login_required, current_user
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =====================================================
# APPLICATION CONFIGURATION
# =====================================================

app = Flask(__name__)

app.config['SECRET_KEY'] = os.environ.get(
    'SECRET_KEY',
    'classenote-secret-key-change-before-production'
)

app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///classenote.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024

app.config['JUSTIFICATION_UPLOAD_FOLDER'] = os.path.join(
    app.instance_path, 'justifications'
)

app.config['ATTENDANCE_UPLOAD_FOLDER'] = os.path.join(
    app.instance_path, 'attendance_sheets'
)

app.config['ATTENDANCE_TEMP_FOLDER'] = os.path.join(
    app.instance_path, 'attendance_temp'
)

for folder in [
    app.config['JUSTIFICATION_UPLOAD_FOLDER'],
    app.config['ATTENDANCE_UPLOAD_FOLDER'],
    app.config['ATTENDANCE_TEMP_FOLDER']
]:
    os.makedirs(folder, exist_ok=True)

ALLOWED_JUSTIFICATION_EXTENSIONS = {'pdf', 'png', 'jpg', 'jpeg'}
ALLOWED_ATTENDANCE_EXTENSIONS = {'png', 'jpg', 'jpeg'}


# =====================================================
# DATABASE AND LOGIN
# =====================================================

db = SQLAlchemy(app)

login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'
login_manager.login_message = 'Veuillez vous connecter pour accéder à cette page.'
login_manager.login_message_category = 'warning'


# =====================================================
# DATABASE MODELS
# =====================================================

class Teacher(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)

    modules = db.relationship(
        'Module',
        backref='teacher',
        cascade='all, delete-orphan',
        lazy=True
    )


class Module(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(50), nullable=False)
    semester = db.Column(db.String(50), nullable=False)

    teacher_id = db.Column(
        db.Integer,
        db.ForeignKey('teacher.id'),
        nullable=False
    )


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    matricule = db.Column(db.String(50), unique=True, nullable=False)
    first_name = db.Column(db.String(100), nullable=False)
    last_name = db.Column(db.String(100), nullable=False)

    enrollments = db.relationship(
        'Enrollment',
        backref='student',
        cascade='all, delete-orphan',
        lazy=True
    )


class Enrollment(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    student_id = db.Column(
        db.Integer,
        db.ForeignKey('student.id'),
        nullable=False
    )

    module_id = db.Column(
        db.Integer,
        db.ForeignKey('module.id'),
        nullable=False
    )

    group_name = db.Column(db.String(50), nullable=False)

    module = db.relationship(
        'Module',
        backref=db.backref(
            'enrollments',
            cascade='all, delete-orphan',
            lazy=True
        )
    )

    grade = db.relationship(
        'Grade',
        backref='enrollment',
        uselist=False,
        cascade='all, delete-orphan'
    )

    __table_args__ = (
        db.UniqueConstraint(
            'student_id',
            'module_id',
            name='unique_student_module'
        ),
    )


class Grade(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    enrollment_id = db.Column(
        db.Integer,
        db.ForeignKey('enrollment.id'),
        nullable=False,
        unique=True
    )

    td_grade = db.Column(db.Float, nullable=True)
    tp_grade = db.Column(db.Float, nullable=True)
    exam_grade = db.Column(db.Float, nullable=True)

    @property
    def average(self):
        grades = [
            self.td_grade,
            self.tp_grade,
            self.exam_grade
        ]

        grades = [grade for grade in grades if grade is not None]

        if not grades:
            return None

        return round(sum(grades) / len(grades), 2)


class AttendanceSession(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    module_id = db.Column(
        db.Integer,
        db.ForeignKey('module.id'),
        nullable=False
    )

    session_date = db.Column(db.Date, nullable=False)
    session_type = db.Column(db.String(50), nullable=False)
    group_name = db.Column(db.String(50), nullable=False)

    module = db.relationship(
        'Module',
        backref=db.backref(
            'attendance_sessions',
            cascade='all, delete-orphan',
            lazy=True
        )
    )

    records = db.relationship(
        'AttendanceRecord',
        backref='session',
        cascade='all, delete-orphan',
        lazy=True
    )


class AttendanceSheetPhoto(db.Model):
    """Photo of the original attendance sheet, stored privately."""

    id = db.Column(db.Integer, primary_key=True)

    session_id = db.Column(
        db.Integer,
        db.ForeignKey('attendance_session.id'),
        nullable=False
    )

    filename = db.Column(db.String(255), nullable=False)

    uploaded_at = db.Column(
        db.DateTime,
        default=datetime.utcnow,
        nullable=False
    )

    session = db.relationship(
        'AttendanceSession',
        backref=db.backref(
            'sheet_photos',
            cascade='all, delete-orphan',
            lazy=True
        )
    )


class AttendanceRecord(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    session_id = db.Column(
        db.Integer,
        db.ForeignKey('attendance_session.id'),
        nullable=False
    )

    enrollment_id = db.Column(
        db.Integer,
        db.ForeignKey('enrollment.id'),
        nullable=False
    )

    is_present = db.Column(
        db.Boolean,
        default=True,
        nullable=False
    )

    enrollment = db.relationship(
        'Enrollment',
        backref=db.backref(
            'attendance_records',
            cascade='all, delete-orphan',
            lazy=True
        )
    )

    __table_args__ = (
        db.UniqueConstraint(
            'session_id',
            'enrollment_id',
            name='unique_attendance_record'
        ),
    )


class AbsenceJustification(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    attendance_record_id = db.Column(
        db.Integer,
        db.ForeignKey('attendance_record.id'),
        nullable=False,
        unique=True
    )

    reason = db.Column(db.String(500), nullable=False)
    filename = db.Column(db.String(255), nullable=False)

    uploaded_at = db.Column(
        db.DateTime,
        default=datetime.utcnow,
        nullable=False
    )

    attendance_record = db.relationship(
        'AttendanceRecord',
        backref=db.backref(
            'justification',
            uselist=False,
            cascade='all, delete-orphan'
        )
    )


# =====================================================
# DATABASE INITIALIZATION AND LOGIN LOADER
# =====================================================

with app.app_context():
    db.create_all()


@login_manager.user_loader
def load_user(user_id):
    try:
        return db.session.get(Teacher, int(user_id))
    except (TypeError, ValueError):
        return None


# =====================================================
# HOME
# =====================================================

@app.route("/service-worker.js")
def service_worker():
    response = send_from_directory(
        app.static_folder,
        "service-worker.js",
        mimetype="application/javascript"
    )
    response.headers["Service-Worker-Allowed"] = "/"
    response.headers["Cache-Control"] = "no-cache"
    return response


@app.route('/')
def index():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))

    return redirect(url_for('login'))


# =====================================================
# REGISTER
# =====================================================

@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip().lower()
        password = request.form.get('password', '')

        if not name or not email or not password:
            flash('Veuillez remplir tous les champs.', 'danger')
            return redirect(url_for('register'))

        if len(password) < 8:
            flash(
                'Le mot de passe doit contenir au moins 8 caractères.',
                'danger'
            )
            return redirect(url_for('register'))

        if Teacher.query.filter_by(email=email).first():
            flash('Cette adresse e-mail est déjà utilisée.', 'danger')
            return redirect(url_for('register'))

        teacher = Teacher(
            name=name,
            email=email,
            password=generate_password_hash(password)
        )

        db.session.add(teacher)
        db.session.commit()

        flash('Votre compte a été créé avec succès !', 'success')
        return redirect(url_for('login'))

    return render_template('register.html')


# =====================================================
# LOGIN
# =====================================================

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        email = request.form.get('email', '').strip().lower()
        password = request.form.get('password', '')

        teacher = Teacher.query.filter_by(email=email).first()

        if teacher and check_password_hash(teacher.password, password):
            login_user(teacher)
            flash('Bienvenue sur ClasseNote !', 'success')
            return redirect(url_for('dashboard'))

        flash('Adresse e-mail ou mot de passe incorrect.', 'danger')

    return render_template('login.html')


# =====================================================
# LOGOUT
# =====================================================

@app.route('/logout')
@login_required
def logout():
    logout_user()
    session.pop('attendance_scan', None)

    flash('Vous avez été déconnecté.', 'success')
    return redirect(url_for('login'))


# =====================================================
# DASHBOARD
# =====================================================

@app.route('/dashboard')
@login_required
def dashboard():
    modules = Module.query.filter_by(
        teacher_id=current_user.id
    ).all()

    total_modules = len(modules)

    total_students = (
        db.session.query(Enrollment.student_id)
        .join(Module)
        .filter(Module.teacher_id == current_user.id)
        .distinct()
        .count()
    )

    total_sessions = (
        AttendanceSession.query
        .join(Module)
        .filter(Module.teacher_id == current_user.id)
        .count()
    )

    total_records = (
        AttendanceRecord.query
        .join(AttendanceSession)
        .join(Module)
        .filter(Module.teacher_id == current_user.id)
        .count()
    )

    present_records = (
        AttendanceRecord.query
        .join(AttendanceSession)
        .join(Module)
        .filter(
            Module.teacher_id == current_user.id,
            AttendanceRecord.is_present.is_(True)
        )
        .count()
    )

    attendance_rate = 0

    if total_records:
        attendance_rate = round(
            present_records / total_records * 100, 1
        )

    recent_sessions = (
        AttendanceSession.query
        .join(Module)
        .filter(Module.teacher_id == current_user.id)
        .order_by(AttendanceSession.session_date.desc())
        .limit(5)
        .all()
    )

    return render_template(
        'dashboard.html',
        teacher=current_user,
        modules=modules,
        total_modules=total_modules,
        total_students=total_students,
        total_sessions=total_sessions,
        attendance_rate=attendance_rate,
        recent_sessions=recent_sessions
    )


# =====================================================
# MODULE MANAGEMENT
# =====================================================

@app.route('/modules', methods=['GET', 'POST'])
@login_required
def modules():
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        code = request.form.get('code', '').strip()
        semester = request.form.get('semester', '').strip()

        if not name or not code or not semester:
            flash('Veuillez remplir tous les champs.', 'danger')
            return redirect(url_for('modules'))

        module = Module(
            name=name,
            code=code,
            semester=semester,
            teacher_id=current_user.id
        )

        db.session.add(module)
        db.session.commit()

        flash('Module ajouté avec succès !', 'success')
        return redirect(url_for('modules'))

    modules_list = Module.query.filter_by(
        teacher_id=current_user.id
    ).order_by(Module.name).all()

    return render_template('modules.html', modules=modules_list)


# =====================================================
# STUDENT MANAGEMENT
# =====================================================

@app.route('/modules/<int:module_id>/edit', methods=['GET', 'POST'])
@login_required
def edit_module(module_id):
    module = Module.query.filter_by(
        id=module_id,
        teacher_id=current_user.id
    ).first_or_404()

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        code = request.form.get('code', '').strip()
        semester = request.form.get('semester', '').strip()

        if not all([name, code, semester]):
            flash("Veuillez remplir tous les champs.", "danger")
            return redirect(url_for(
                'edit_module',
                module_id=module.id
            ))

        module.name = name
        module.code = code
        module.semester = semester

        try:
            db.session.commit()
        except Exception:
            db.session.rollback()
            app.logger.exception("Module update failed")
            flash("Impossible de modifier le module.", "danger")
            return redirect(url_for(
                'edit_module',
                module_id=module.id
            ))

        flash("Module modifi\u00e9 avec succ\u00e8s !", "success")
        return redirect(url_for('modules'))

    return render_template(
        'edit_module.html',
        module=module
    )


@app.route('/modules/<int:module_id>/delete', methods=['POST'])
@login_required
def delete_module(module_id):
    module = Module.query.filter_by(
        id=module_id,
        teacher_id=current_user.id
    ).first_or_404()

    # Collect uploaded files belonging to this module.
    files_to_delete = []

    for attendance_session in module.attendance_sessions:
        for photo in attendance_session.sheet_photos:
            files_to_delete.append((
                app.config['ATTENDANCE_UPLOAD_FOLDER'],
                photo.filename
            ))

        for record in attendance_session.records:
            if record.justification:
                files_to_delete.append((
                    app.config['JUSTIFICATION_UPLOAD_FOLDER'],
                    record.justification.filename
                ))

    module_name = module.name

    try:
        # Existing SQLAlchemy cascades remove module-related records.
        # Student profiles themselves are NOT deleted.
        db.session.delete(module)
        db.session.commit()

    except Exception:
        db.session.rollback()
        app.logger.exception("Module deletion failed")
        flash("Impossible de supprimer ce module. Aucune modification n'a été enregistrée.", "danger")
        return redirect(url_for('modules'))

    # Delete uploaded files only after the database commit succeeds.
    cleanup_failed = False

    for folder, filename in files_to_delete:
        if not filename or os.path.basename(filename) != filename:
            continue

        filepath = os.path.join(folder, filename)

        try:
            if os.path.isfile(filepath):
                os.remove(filepath)
        except OSError:
            cleanup_failed = True
            app.logger.exception("Could not remove uploaded module file")

    flash(f"Le module « {module_name} » a été supprimé.", "success")

    if cleanup_failed:
        flash("Certains fichiers associés n'ont pas pu être supprimés.", "warning")

    return redirect(url_for('modules'))


@app.route('/students', methods=['GET', 'POST'])
@login_required
def students():
    teacher_modules = Module.query.filter_by(
        teacher_id=current_user.id
    ).all()

    if request.method == 'POST':
        matricule = request.form.get('matricule', '').strip()
        last_name = request.form.get('last_name', '').strip()
        first_name = request.form.get('first_name', '').strip()
        module_id = request.form.get('module_id', type=int)
        group_name = request.form.get('group_name', '').strip()

        if not all([
            matricule, last_name, first_name, module_id, group_name
        ]):
            flash('Veuillez remplir tous les champs.', 'danger')
            return redirect(url_for('students'))

        module = Module.query.filter_by(
            id=module_id,
            teacher_id=current_user.id
        ).first()

        if not module:
            flash('Module invalide.', 'danger')
            return redirect(url_for('students'))

        student = Student.query.filter_by(
            matricule=matricule
        ).first()

        if student:
            if (
                student.first_name.lower() != first_name.lower()
                or student.last_name.lower() != last_name.lower()
            ):
                flash(
                    'Ce matricule appartient déjà à un autre étudiant.',
                    'danger'
                )
                return redirect(url_for('students'))
        else:
            student = Student(
                matricule=matricule,
                first_name=first_name,
                last_name=last_name
            )

            db.session.add(student)
            db.session.flush()

        existing_enrollment = Enrollment.query.filter_by(
            student_id=student.id,
            module_id=module.id
        ).first()

        if existing_enrollment:
            flash(
                'Cet étudiant est déjà inscrit dans ce module.',
                'warning'
            )
            return redirect(url_for('students'))

        db.session.add(Enrollment(
            student_id=student.id,
            module_id=module.id,
            group_name=group_name
        ))

        db.session.commit()

        flash('Étudiant ajouté avec succès !', 'success')
        return redirect(url_for('students'))

    search = request.args.get('search', '').strip()
    selected_module_id = request.args.get('module_id', type=int)

    query = (
        Enrollment.query
        .join(Module)
        .join(Student)
        .filter(Module.teacher_id == current_user.id)
    )

    if search:
        query = query.filter(db.or_(
            Student.matricule.ilike(f'%{search}%'),
            Student.first_name.ilike(f'%{search}%'),
            Student.last_name.ilike(f'%{search}%')
        ))

    if selected_module_id:
        query = query.filter(
            Enrollment.module_id == selected_module_id
        )

    enrollments = query.order_by(
        Student.last_name,
        Student.first_name
    ).all()

    return render_template(
        'students.html',
        modules=teacher_modules,
        enrollments=enrollments,
        search=search,
        selected_module_id=selected_module_id
    )


# =====================================================
# EDIT STUDENT
# =====================================================

@app.route('/students/edit/<int:enrollment_id>', methods=['GET', 'POST'])
@login_required
def edit_student(enrollment_id):
    enrollment = (
        Enrollment.query
        .join(Module)
        .filter(
            Enrollment.id == enrollment_id,
            Module.teacher_id == current_user.id
        )
        .first_or_404()
    )

    student = enrollment.student

    if request.method == 'POST':
        matricule = request.form.get('matricule', '').strip()
        first_name = request.form.get('first_name', '').strip()
        last_name = request.form.get('last_name', '').strip()
        group_name = request.form.get('group_name', '').strip()

        if not all([matricule, first_name, last_name, group_name]):
            flash('Veuillez remplir tous les champs.', 'danger')
            return redirect(url_for(
                'edit_student',
                enrollment_id=enrollment.id
            ))

        existing_student = Student.query.filter(
            Student.matricule == matricule,
            Student.id != student.id
        ).first()

        if existing_student:
            flash('Ce matricule est déjà utilisé.', 'danger')
            return redirect(url_for(
                'edit_student',
                enrollment_id=enrollment.id
            ))

        student.matricule = matricule
        student.first_name = first_name
        student.last_name = last_name
        enrollment.group_name = group_name

        db.session.commit()

        flash('Informations de l’étudiant mises à jour.', 'success')
        return redirect(url_for('students'))

    return render_template(
        'edit_student.html',
        enrollment=enrollment,
        student=student
    )


# =====================================================
# DELETE STUDENT ENROLLMENT
# =====================================================

@app.route('/students/delete/<int:enrollment_id>', methods=['POST'])
@login_required
def delete_student(enrollment_id):
    enrollment = (
        Enrollment.query
        .join(Module)
        .filter(
            Enrollment.id == enrollment_id,
            Module.teacher_id == current_user.id
        )
        .first_or_404()
    )

    student = enrollment.student

    db.session.delete(enrollment)
    db.session.flush()

    if not student.enrollments:
        db.session.delete(student)

    db.session.commit()

    flash('Inscription supprimée avec succès.', 'success')
    return redirect(url_for('students'))


# =====================================================
# HELPER: GET TEACHER'S MODULE GROUPS
# =====================================================

def get_module_groups(module_id):
    return [
        row[0] for row in (
            db.session.query(Enrollment.group_name)
            .filter(Enrollment.module_id == module_id)
            .distinct()
            .order_by(Enrollment.group_name)
            .all()
        )
    ]


# =====================================================
# OCR HELPER: NORMALIZE AND MATCH STUDENT NAMES
# =====================================================

def normalize_student_name(value):
    value = str(value or '').lower().strip()

    value = unicodedata.normalize('NFKD', value)
    value = ''.join(
        char for char in value
        if not unicodedata.combining(char)
    )

    value = re.sub(r'[^a-z0-9\s]', ' ', value)
    value = re.sub(r'\s+', ' ', value).strip()

    return value


def match_ocr_names(recognized_lines, enrollments):
    """
    Suggest possible matches using students' full names.
    Results are suggestions only and must be verified.
    """

    detected_text = normalize_student_name(
        ' '.join(
            line.get('text', '')
            for line in recognized_lines
        )
    )

    detected_words = detected_text.split()
    matched_ids = set()

    if not detected_words:
        return matched_ids

    for enrollment in enrollments:

        student = enrollment.student

        full_name = normalize_student_name(
            f'{student.first_name} {student.last_name}'
        )

        reverse_name = normalize_student_name(
            f'{student.last_name} {student.first_name}'
        )

        if not full_name:
            continue

        if (
            full_name in detected_text
            or reverse_name in detected_text
        ):
            matched_ids.add(enrollment.id)
            continue

        name_words = full_name.split()

        # Require at least two name components.
        if len(name_words) < 2:
            continue

        matched_words = 0

        for name_word in name_words:

            best_score = max(
                (
                    SequenceMatcher(
                        None,
                        name_word,
                        detected_word
                    ).ratio()
                    for detected_word in detected_words
                ),
                default=0
            )

            if best_score >= 0.82:
                matched_words += 1

        if matched_words == len(name_words):
            matched_ids.add(enrollment.id)

    return matched_ids

# =====================================================
# ATTENDANCE MANAGEMENT
# =====================================================

@app.route('/attendance', methods=['GET', 'POST'])
@login_required
def attendance():
    if request.method == 'POST':
        module_id = request.form.get('module_id', type=int)
        group_name = request.form.get('group_name', '').strip()
        session_date_text = request.form.get('session_date', '')
        session_type = request.form.get('session_type', '')

        module = Module.query.filter_by(
            id=module_id,
            teacher_id=current_user.id
        ).first()

        if not module:
            flash('Module invalide.', 'danger')
            return redirect(url_for('attendance'))

        if not group_name or not session_date_text:
            flash('Veuillez remplir tous les champs.', 'danger')
            return redirect(url_for(
                'attendance',
                module_id=module_id,
                group_name=group_name
            ))

        if group_name not in get_module_groups(module.id):
            flash('Groupe invalide.', 'danger')
            return redirect(url_for('attendance'))

        if session_type not in ['Cours', 'TD', 'TP']:
            flash('Type de séance invalide.', 'danger')
            return redirect(url_for('attendance'))

        try:
            session_date = date.fromisoformat(session_date_text)
        except (ValueError, TypeError):
            flash('Date invalide.', 'danger')
            return redirect(url_for('attendance'))

        enrollments = Enrollment.query.filter_by(
            module_id=module.id,
            group_name=group_name
        ).all()

        if not enrollments:
            flash('Aucun étudiant trouvé dans ce groupe.', 'warning')
            return redirect(url_for(
                'attendance',
                module_id=module.id,
                group_name=group_name
            ))

        attendance_session = AttendanceSession(
            module_id=module.id,
            session_date=session_date,
            session_type=session_type,
            group_name=group_name
        )

        db.session.add(attendance_session)
        db.session.flush()

        for enrollment in enrollments:
            attendance_value = request.form.get(
                f'attendance_{enrollment.id}'
            )

            if attendance_value not in ['present', 'absent']:
                db.session.rollback()
                flash(
                    'Veuillez sélectionner le statut de chaque étudiant.',
                    'danger'
                )
                return redirect(url_for(
                    'attendance',
                    module_id=module.id,
                    group_name=group_name
                ))

            db.session.add(AttendanceRecord(
                session_id=attendance_session.id,
                enrollment_id=enrollment.id,
                is_present=(attendance_value == 'present')
            ))

        db.session.commit()

        flash(
            'Feuille de présence enregistrée avec succès !',
            'success'
        )

        return redirect(url_for(
            'attendance',
            module_id=module.id,
            group_name=group_name
        ))

    teacher_modules = Module.query.filter_by(
        teacher_id=current_user.id
    ).order_by(Module.name).all()

    selected_module_id = request.args.get('module_id', type=int)
    selected_group = request.args.get('group_name', '')

    selected_module = None
    groups = []
    enrollments = []

    if selected_module_id:
        selected_module = Module.query.filter_by(
            id=selected_module_id,
            teacher_id=current_user.id
        ).first()

        if selected_module:
            groups = get_module_groups(selected_module.id)

            if selected_group in groups:
                enrollments = (
                    Enrollment.query
                    .filter_by(
                        module_id=selected_module.id,
                        group_name=selected_group
                    )
                    .join(Student)
                    .order_by(
                        Student.last_name,
                        Student.first_name
                    )
                    .all()
                )
        else:
            selected_module_id = None
            selected_group = ''

    return render_template(
        'attendance.html',
        modules=teacher_modules,
        selected_module=selected_module,
        selected_module_id=selected_module_id,
        groups=groups,
        selected_group=selected_group,
        enrollments=enrollments,
        today=date.today().isoformat()
    )


# =====================================================
# OCR: UPLOAD AND RECOGNIZE MULTIPLE PHOTOS
# =====================================================

@app.route('/attendance/scan', methods=['GET', 'POST'])
@login_required
def attendance_scan():

    teacher_modules = Module.query.filter_by(
        teacher_id=current_user.id
    ).order_by(Module.name).all()

    if request.method == 'GET':

        selected_module_id = request.args.get(
            'module_id', type=int
        )

        selected_group = request.args.get(
            'group_name', ''
        ).strip()

        selected_module = None
        groups = []

        if selected_module_id:

            selected_module = Module.query.filter_by(
                id=selected_module_id,
                teacher_id=current_user.id
            ).first()

            if selected_module:
                groups = get_module_groups(selected_module.id)

                if selected_group not in groups:
                    selected_group = ''
            else:
                selected_module_id = None

        return render_template(
            'attendance_scan.html',
            modules=teacher_modules,
            selected_module=selected_module,
            selected_module_id=selected_module_id,
            groups=groups,
            selected_group=selected_group,
            today=date.today().isoformat(),
            session_date=date.today().isoformat(),
            session_type='',
            enrollments=[],
            recognized_lines=[],
            matched_enrollment_ids=[],
            scan_token=None
        )

    # Get session information

    module_id = request.form.get('module_id', type=int)
    group_name = request.form.get('group_name', '').strip()
    session_date_text = request.form.get('session_date', '')
    session_type = request.form.get('session_type', '')

    uploaded_files = [
        file for file in request.files.getlist('images')
        if file and file.filename
    ]

    module = Module.query.filter_by(
        id=module_id,
        teacher_id=current_user.id
    ).first()

    if not module:
        flash('Module invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    groups = get_module_groups(module.id)

    if group_name not in groups:
        flash('Groupe invalide.', 'danger')
        return redirect(url_for(
            'attendance_scan',
            module_id=module.id
        ))

    if session_type not in ['Cours', 'TD', 'TP']:
        flash('Type de séance invalide.', 'danger')
        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

    try:
        session_date = date.fromisoformat(session_date_text)
    except (ValueError, TypeError):
        flash('Date invalide.', 'danger')
        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

    if not uploaded_files:
        flash('Veuillez sélectionner au moins une photo.', 'danger')
        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

    if len(uploaded_files) > 10:
        flash('Vous pouvez importer 10 photos maximum.', 'danger')
        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

    token = uuid.uuid4().hex
    temporary_paths = []

    try:

        recognized_lines = []

        # Process every uploaded image using Gemini through Activepieces.

        for index, uploaded_file in enumerate(uploaded_files, start=1):

            original_filename = secure_filename(uploaded_file.filename)

            extension = os.path.splitext(
                original_filename
            )[1].lower().lstrip('.')

            if extension not in ALLOWED_ATTENDANCE_EXTENSIONS:
                raise ValueError(
                    'Format non autorisé. Utilisez JPG, JPEG ou PNG.'
                )

            temporary_filename = f'{token}_{index}.{extension}'

            temporary_path = os.path.join(
                app.config['ATTENDANCE_TEMP_FOLDER'],
                temporary_filename
            )

            uploaded_file.save(temporary_path)
            temporary_paths.append(temporary_path)

            students = send_attendance_image_to_gemini(
                image_path=temporary_path,
                original_filename=original_filename,
                request_id=f'{token}_{index}',
                module_name=module.name,
                group_name=group_name,
                session_date=session_date.isoformat(),
                session_type=session_type
            )

            for student in students:
                item = dict(student)
                item['photo_number'] = index
                recognized_lines.append(item)
        enrollments = (
            Enrollment.query
            .filter_by(
                module_id=module.id,
                group_name=group_name
            )
            .join(Student)
            .order_by(
                Student.last_name,
                Student.first_name
            )
            .all()
        )

        if not enrollments:
            raise ValueError(
                'Aucun étudiant trouvé dans ce groupe.'
            )

        matched_enrollment_ids = match_ocr_names(
            recognized_lines,
            enrollments
        )

        # Store scan information in the teacher's session.

        session['attendance_scan'] = {
            'token': token,
            'teacher_id': current_user.id,
            'module_id': module.id,
            'group_name': group_name,
            'session_date': session_date.isoformat(),
            'session_type': session_type,
            'photo_count': len(temporary_paths)
        }

        flash(
            f'{len(temporary_paths)} photo(s) analysée(s). '
            f'{len(matched_enrollment_ids)} correspondance(s) '
            'possible(s) trouvée(s). Vérifiez les résultats.',
            'info'
        )

        return render_template(
            'attendance_scan.html',
            modules=teacher_modules,
            selected_module=module,
            selected_module_id=module.id,
            groups=groups,
            selected_group=group_name,
            today=session_date.isoformat(),
            session_date=session_date.isoformat(),
            session_type=session_type,
            enrollments=enrollments,
            recognized_lines=recognized_lines,
            matched_enrollment_ids=list(
                matched_enrollment_ids
            ),
            scan_token=token
        )

    except ValueError as error:

        for path in temporary_paths:
            if os.path.exists(path):
                os.remove(path)

        session.pop('attendance_scan', None)

        flash(str(error), 'danger')

        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

    except Exception:

        for path in temporary_paths:
            if os.path.exists(path):
                os.remove(path)

        session.pop('attendance_scan', None)

        app.logger.exception(
            'Erreur pendant la reconnaissance OCR'
        )

        flash(
            'Impossible de traiter les photos. '
            'Vérifiez les fichiers et réessayez.',
            'danger'
        )

        return redirect(url_for(
            'attendance_scan',
            module_id=module.id,
            group_name=group_name
        ))

# =====================================================
# OCR: CONFIRM AND SAVE MULTIPLE PHOTOS
# =====================================================

@app.route('/attendance/scan/confirm', methods=['POST'])
@login_required
def attendance_scan_confirm():

    module_id = request.form.get('module_id', type=int)
    group_name = request.form.get('group_name', '').strip()
    session_date_text = request.form.get('session_date', '')
    session_type = request.form.get('session_type', '')
    token = request.form.get('scan_token', '').strip()

    scan_data = session.get('attendance_scan')

    if (
        not scan_data
        or not token
        or scan_data.get('token') != token
        or scan_data.get('teacher_id') != current_user.id
        or scan_data.get('module_id') != module_id
        or scan_data.get('group_name') != group_name
        or scan_data.get('session_date') != session_date_text
        or scan_data.get('session_type') != session_type
    ):
        flash('Session de reconnaissance invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    if not token.isalnum() or len(token) != 32:
        flash('Jeton de reconnaissance invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    module = Module.query.filter_by(
        id=module_id,
        teacher_id=current_user.id
    ).first()

    if not module:
        flash('Module invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    if group_name not in get_module_groups(module.id):
        flash('Groupe invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    if session_type not in ['Cours', 'TD', 'TP']:
        flash('Type de séance invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    try:
        session_date = date.fromisoformat(session_date_text)
    except (ValueError, TypeError):
        flash('Date invalide.', 'danger')
        return redirect(url_for('attendance_scan'))

    # Find every temporary photo belonging to this scan.

    temporary_matches = glob.glob(
        os.path.join(
            app.config['ATTENDANCE_TEMP_FOLDER'],
            token + '_*'
        )
    )

    expected_count = scan_data.get('photo_count', 0)

    if (
        not temporary_matches
        or len(temporary_matches) != expected_count
    ):
        flash(
            'Une ou plusieurs photos temporaires sont introuvables. '
            'Veuillez recommencer.',
            'danger'
        )
        return redirect(url_for('attendance_scan'))

    for path in temporary_matches:

        extension = os.path.splitext(path)[1].lower().lstrip('.')

        if extension not in ALLOWED_ATTENDANCE_EXTENSIONS:
            flash('Format de photo invalide.', 'danger')
            return redirect(url_for('attendance_scan'))

    enrollments = (
        Enrollment.query
        .filter_by(
            module_id=module.id,
            group_name=group_name
        )
        .all()
    )

    if not enrollments:
        flash('Aucun étudiant trouvé dans ce groupe.', 'warning')
        return redirect(url_for('attendance_scan'))

    attendance_values = {}

    for enrollment in enrollments:

        value = request.form.get(
            f'attendance_{enrollment.id}'
        )

        if value not in ['present', 'absent']:
            flash(
                'Veuillez vérifier le statut de chaque étudiant.',
                'danger'
            )
            return redirect(url_for(
                'attendance_scan',
                module_id=module.id,
                group_name=group_name
            ))

        attendance_values[enrollment.id] = value

    moved_files = []

    try:

        attendance_session = AttendanceSession(
            module_id=module.id,
            session_date=session_date,
            session_type=session_type,
            group_name=group_name
        )

        db.session.add(attendance_session)
        db.session.flush()

        for enrollment in enrollments:

            db.session.add(AttendanceRecord(
                session_id=attendance_session.id,
                enrollment_id=enrollment.id,
                is_present=(
                    attendance_values[enrollment.id] == 'present'
                )
            ))

        # Move and register every original photo.

        for temporary_path in temporary_matches:

            extension = os.path.splitext(
                temporary_path
            )[1].lower().lstrip('.')

            permanent_filename = (
                f'{uuid.uuid4().hex}.{extension}'
            )

            permanent_path = os.path.join(
                app.config['ATTENDANCE_UPLOAD_FOLDER'],
                permanent_filename
            )

            shutil.move(temporary_path, permanent_path)
            moved_files.append(permanent_path)

            db.session.add(AttendanceSheetPhoto(
                session_id=attendance_session.id,
                filename=permanent_filename
            ))

        db.session.commit()

        session.pop('attendance_scan', None)

        flash(
            f'Présences enregistrées avec succès ! '
            f'{len(moved_files)} photo(s) sauvegardée(s).',
            'success'
        )

        return redirect(url_for(
            'attendance',
            module_id=module.id,
            group_name=group_name
        ))

    except Exception:

        db.session.rollback()

        for path in temporary_matches:
            if os.path.exists(path):
                os.remove(path)

        for path in moved_files:
            if os.path.exists(path):
                os.remove(path)

        session.pop('attendance_scan', None)

        app.logger.exception(
            'Erreur lors de la sauvegarde de la feuille OCR'
        )

        flash(
            'Une erreur est survenue lors de la sauvegarde.',
            'danger'
        )

        return redirect(url_for('attendance_scan'))

# =====================================================
# PROTECTED ATTENDANCE SHEET PHOTO
# =====================================================

@app.route('/attendance/sheet/<int:photo_id>')
@login_required
def view_attendance_sheet(photo_id):

    photo = (
        AttendanceSheetPhoto.query
        .join(AttendanceSession)
        .join(Module)
        .filter(
            AttendanceSheetPhoto.id == photo_id,
            Module.teacher_id == current_user.id
        )
        .first_or_404()
    )

    return send_from_directory(
        app.config['ATTENDANCE_UPLOAD_FOLDER'],
        photo.filename,
        as_attachment=False
    )


# =====================================================
# GRADES MANAGEMENT
# =====================================================

@app.route('/grades', methods=['GET', 'POST'])
@login_required
def grades():

    if request.method == 'POST':

        module_id = request.form.get('module_id', type=int)
        group_name = request.form.get('group_name', '').strip()

        module = Module.query.filter_by(
            id=module_id,
            teacher_id=current_user.id
        ).first()

        if not module:
            flash('Module invalide.', 'danger')
            return redirect(url_for('grades'))

        if group_name not in get_module_groups(module.id):
            flash('Groupe invalide.', 'danger')
            return redirect(url_for('grades'))

        enrollments = Enrollment.query.filter_by(
            module_id=module.id,
            group_name=group_name
        ).all()

        if not enrollments:
            flash(
                'Aucun étudiant trouvé dans ce groupe.',
                'warning'
            )
            return redirect(url_for('grades'))

        try:

            for enrollment in enrollments:

                grade = Grade.query.filter_by(
                    enrollment_id=enrollment.id
                ).first()

                if not grade:
                    grade = Grade(enrollment_id=enrollment.id)
                    db.session.add(grade)

                for field in [
                    'td_grade',
                    'tp_grade',
                    'exam_grade'
                ]:

                    value = request.form.get(
                        f'{field}_{enrollment.id}',
                        ''
                    ).strip()

                    if value == '':
                        setattr(grade, field, None)

                    else:
                        score = float(value)

                        if not 0 <= score <= 20:
                            raise ValueError(
                                'Les notes doivent être comprises entre 0 et 20.'
                            )

                        setattr(grade, field, score)

            db.session.commit()

            flash(
                'Notes enregistrées avec succès !',
                'success'
            )

        except ValueError as error:
            db.session.rollback()

            flash(
                str(error) or 'Veuillez vérifier les notes saisies.',
                'danger'
            )

        except Exception:
            db.session.rollback()

            app.logger.exception(
                'Erreur pendant la sauvegarde des notes'
            )

            flash(
                'Une erreur est survenue lors de l’enregistrement.',
                'danger'
            )

        return redirect(url_for(
            'grades',
            module_id=module.id,
            group_name=group_name
        ))

    teacher_modules = Module.query.filter_by(
        teacher_id=current_user.id
    ).order_by(Module.name).all()

    selected_module_id = request.args.get(
        'module_id',
        type=int
    )

    selected_group = request.args.get(
        'group_name',
        ''
    )

    selected_module = None
    groups = []
    enrollments = []

    if selected_module_id:

        selected_module = Module.query.filter_by(
            id=selected_module_id,
            teacher_id=current_user.id
        ).first()

        if selected_module:

            groups = get_module_groups(selected_module.id)

            if selected_group in groups:

                enrollments = (
                    Enrollment.query
                    .filter_by(
                        module_id=selected_module.id,
                        group_name=selected_group
                    )
                    .join(Student)
                    .order_by(
                        Student.last_name,
                        Student.first_name
                    )
                    .all()
                )

        else:
            selected_module_id = None
            selected_group = ''

    return render_template(
        'grades.html',
        modules=teacher_modules,
        selected_module=selected_module,
        selected_module_id=selected_module_id,
        groups=groups,
        selected_group=selected_group,
        enrollments=enrollments
    )


# =====================================================
# ABSENCE JUSTIFICATIONS
# =====================================================


@app.route('/justifications', methods=['GET', 'POST'])
@login_required
def justifications():

    if request.method == 'POST':

        attendance_record_id = request.form.get('attendance_record_id', type=int)
        reason = request.form.get('reason', '').strip()
        document = request.files.get('document')

        if not attendance_record_id:
            flash("Veuillez sélectionner une absence.", "error")
            return redirect(url_for('justifications'))

        if not reason or len(reason) > 500:
            flash("Veuillez saisir un motif valide (500 caractères maximum).", "error")
            return redirect(url_for('justifications'))

        if not document or not document.filename:
            flash("Veuillez joindre un document justificatif.", "error")
            return redirect(url_for('justifications'))

        allowed_extensions = {'pdf', 'png', 'jpg', 'jpeg'}

        extension = document.filename.rsplit('.', 1)[-1].lower() if '.' in document.filename else ''

        if extension not in allowed_extensions:
            flash("Format de fichier non autorisé.", "error")
            return redirect(url_for('justifications'))

        # Verify that the absence belongs to the current teacher.
        record = (
            AttendanceRecord.query
            .join(AttendanceSession)
            .join(Module)
            .filter(
                AttendanceRecord.id == attendance_record_id,
                AttendanceRecord.is_present.is_(False),
                Module.teacher_id == current_user.id
            )
            .first()
        )

        if not record:
            flash("Absence introuvable ou accès non autorisé.", "error")
            return redirect(url_for('justifications'))

        if record.justification:
            flash("Cette absence possède déjà une justification.", "error")
            return redirect(url_for('justifications'))

        try:
            filename = f"{uuid.uuid4().hex}.{extension}"
            filepath = os.path.join(
                app.config['JUSTIFICATION_UPLOAD_FOLDER'],
                filename
            )

            document.save(filepath)

            justification = AbsenceJustification(
                attendance_record_id=record.id,
                reason=reason,
                filename=filename
            )

            db.session.add(justification)
            db.session.commit()

            flash("Justification ajoutée avec succès.", "success")

        except Exception:
            db.session.rollback()

            if 'filepath' in locals() and os.path.exists(filepath):
                os.remove(filepath)

            flash("Une erreur est survenue lors de l'enregistrement.", "error")

        return redirect(url_for('justifications'))

    # All absence records belonging to this teacher.
    absence_records = (
        AttendanceRecord.query
        .join(AttendanceSession)
        .join(Module)
        .filter(
            AttendanceRecord.is_present.is_(False),
            Module.teacher_id == current_user.id
        )
        .order_by(AttendanceSession.session_date.desc())
        .all()
    )

    # Only the current teacher's modules.
    modules = (
        Module.query
        .filter_by(teacher_id=current_user.id)
        .order_by(Module.name.asc())
        .all()
    )

    return render_template(
        'justifications.html',
        absence_records=absence_records,
        modules=modules
    )



# =====================================================
# PROTECTED JUSTIFICATION DOCUMENT
# =====================================================

@app.route('/justifications/file/<int:justification_id>')
@login_required
def view_justification(justification_id):

    justification = (
        AbsenceJustification.query
        .join(AttendanceRecord)
        .join(AttendanceSession)
        .join(Module)
        .filter(
            AbsenceJustification.id == justification_id,
            Module.teacher_id == current_user.id
        )
        .first_or_404()
    )

    return send_from_directory(
        app.config['JUSTIFICATION_UPLOAD_FOLDER'],
        justification.filename,
        as_attachment=False
    )


# =====================================================
# REPORT HELPER
# =====================================================

def calculate_student_report(enrollment):

    student = enrollment.student
    grade = enrollment.grade

    records = (
        AttendanceRecord.query
        .join(AttendanceSession)
        .filter(
            AttendanceRecord.enrollment_id == enrollment.id,
            AttendanceSession.module_id == enrollment.module_id
        )
        .all()
    )

    absences = [
        record for record in records
        if not record.is_present
    ]

    justified = [
        record for record in absences
        if record.justification
    ]

    unjustified = len(absences) - len(justified)

    average = grade.average if grade else None

    if average is None:
        decision = 'Non calculée'
    elif average >= 10:
        decision = 'Admis'
    else:
        decision = 'Ajourné'

    return {
        'student': student,
        'enrollment': enrollment,
        'grade': grade,
        'records': records,
        'total_sessions': len(records),
        'total_absences': len(absences),
        'justified': len(justified),
        'unjustified': unjustified,
        'average': average,
        'decision': decision
    }


# =====================================================
# GENERAL REPORTS
# =====================================================

@app.route('/reports')
@login_required
def reports():

    modules_list = Module.query.filter_by(
        teacher_id=current_user.id
    ).order_by(Module.name).all()

    module_id = request.args.get('module_id', type=int)

    selected_module = None
    report_rows = []

    if module_id:

        selected_module = Module.query.filter_by(
            id=module_id,
            teacher_id=current_user.id
        ).first_or_404()

        enrollments = (
            Enrollment.query
            .filter_by(module_id=selected_module.id)
            .join(Student)
            .order_by(
                Student.last_name,
                Student.first_name
            )
            .all()
        )

        report_rows = [
            calculate_student_report(enrollment)
            for enrollment in enrollments
        ]

    return render_template(
        'reports.html',
        modules=modules_list,
        selected_module=selected_module,
        report_rows=report_rows
    )


# =====================================================
# INDIVIDUAL STUDENT REPORT
# =====================================================

@app.route('/reports/student/<int:enrollment_id>')
@login_required
def student_report(enrollment_id):

    enrollment = (
        Enrollment.query
        .join(Module)
        .filter(
            Enrollment.id == enrollment_id,
            Module.teacher_id == current_user.id
        )
        .first_or_404()
    )

    report = calculate_student_report(enrollment)

    return render_template(
        'student_report.html',
        report=report
    )


# =====================================================
# EXCEL REPORT EXPORT
# =====================================================

@app.route('/reports/export/<int:module_id>')
@login_required
def export_report(module_id):

    module = Module.query.filter_by(
        id=module_id,
        teacher_id=current_user.id
    ).first_or_404()

    enrollments = (
        Enrollment.query
        .filter_by(module_id=module.id)
        .join(Student)
        .order_by(
            Student.last_name,
            Student.first_name
        )
        .all()
    )

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = 'Bilan étudiants'

    sheet.append([
        'Matricule',
        'Nom',
        'Prénom',
        'Groupe',
        'Note TD',
        'Note TP',
        'Note Examen',
        'Moyenne',
        'Séances',
        'Absences',
        'Absences justifiées',
        'Absences non justifiées',
        'Décision'
    ])

    attendance_sheet = workbook.create_sheet('Présences')

    attendance_sheet.append([
        'Matricule',
        'Nom',
        'Prénom',
        'Date',
        'Module',
        'Type de séance',
        'Groupe',
        'Statut'
    ])

    justification_sheet = workbook.create_sheet('Justifications')

    justification_sheet.append([
        'Matricule',
        'Nom',
        'Prénom',
        'Date',
        'Type de séance',
        'Motif',
        'Document'
    ])

    for enrollment in enrollments:

        report = calculate_student_report(enrollment)
        student = enrollment.student
        grade = enrollment.grade

        sheet.append([
            student.matricule,
            student.last_name,
            student.first_name,
            enrollment.group_name,
            grade.td_grade if grade else None,
            grade.tp_grade if grade else None,
            grade.exam_grade if grade else None,
            report['average'],
            report['total_sessions'],
            report['total_absences'],
            report['justified'],
            report['unjustified'],
            report['decision']
        ])

        for record in report['records']:

            attendance_session = record.session

            attendance_sheet.append([
                student.matricule,
                student.last_name,
                student.first_name,
                attendance_session.session_date.strftime('%d/%m/%Y'),
                module.name,
                attendance_session.session_type,
                attendance_session.group_name,
                'Présent' if record.is_present else 'Absent'
            ])

            if not record.is_present and record.justification:

                justification_sheet.append([
                    student.matricule,
                    student.last_name,
                    student.first_name,
                    attendance_session.session_date.strftime('%d/%m/%Y'),
                    attendance_session.session_type,
                    record.justification.reason,
                    record.justification.filename
                ])

    # Format the workbook
    for worksheet in workbook.worksheets:

        worksheet.freeze_panes = 'A2'
        worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:

            cell.font = Font(
                bold=True,
                color='FFFFFF'
            )

            cell.fill = PatternFill(
                fill_type='solid',
                fgColor='142440'
            )

            cell.alignment = Alignment(
                horizontal='center',
                vertical='center'
            )

        worksheet.row_dimensions[1].height = 30

        for column in worksheet.columns:

            max_length = 0
            column_letter = get_column_letter(
                column[0].column
            )

            for cell in column:

                if cell.value is not None:
                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            worksheet.column_dimensions[
                column_letter
            ].width = min(max_length + 4, 35)

    output = BytesIO()

    workbook.save(output)
    output.seek(0)

    filename = (
        f'ClasseNote_{secure_filename(module.code)}.xlsx'
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            'application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.sheet'
        )
    )
def send_attendance_image_to_gemini(
    image_path,
    original_filename,
    request_id,
    module_name,
    group_name,
    session_date,
    session_type
):
    """
    Upload an attendance image to private Supabase Storage,
    send its temporary signed URL to Activepieces,
    and receive Gemini's recognized student names.
    """

    webhook_url = os.environ.get('CLASSENOTE_WEBHOOK_URL')
    supabase_url = os.environ.get('SUPABASE_URL')
    supabase_key = os.environ.get('SUPABASE_SERVICE_KEY')

    if not webhook_url or not supabase_url or not supabase_key:
        raise RuntimeError(
            'Configuration Supabase ou Activepieces manquante.'
        )

    supabase = create_client(supabase_url, supabase_key)

    extension = os.path.splitext(original_filename)[1].lower()

    mime_types = {
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.png': 'image/png'
    }

    mime_type = mime_types.get(extension)

    if not mime_type:
        raise ValueError('Format image non autorisé.')

    storage_path = (
        f"scans/{request_id}/"
        f"{uuid.uuid4().hex}{extension}"
    )

    # Read the uploaded image.
    with open(image_path, 'rb') as image_file:
        image_bytes = image_file.read()

    # Upload the image to the private Supabase bucket.
    supabase.storage.from_('attendance-sheets').upload(
        storage_path,
        image_bytes,
        file_options={
            'content-type': mime_type,
            'upsert': 'false'
        }
    )

    # Generate a temporary signed URL.
    signed_result = (
        supabase.storage
        .from_('attendance-sheets')
        .create_signed_url(storage_path, 600)
    )

    signed_url = (
        signed_result.get('signedURL')
        or signed_result.get('signedUrl')
    )

    if not signed_url:
        raise RuntimeError(
            'Impossible de créer le lien temporaire de la photo.'
        )

    # Normalize relative signed URLs if returned by the SDK.
    if signed_url.startswith('/storage/v1/'):
        signed_url = supabase_url.rstrip('/') + signed_url

    elif signed_url.startswith('/'):
        signed_url = (
            supabase_url.rstrip('/')
            + '/storage/v1'
            + signed_url
        )

    # Send the image URL and session information to Activepieces.
    payload = {
        'request_id': request_id,
        'image_url': signed_url,
        'filename': secure_filename(original_filename),
        'module_name': module_name,
        'group_name': group_name,
        'session_date': session_date,
        'session_type': session_type
    }

    response = requests.post(
        webhook_url,
        json=payload,
        timeout=180
    )

    response.raise_for_status()

    try:
        result = response.json()
    except ValueError as error:
        raise RuntimeError(
            'Activepieces n’a pas retourné une réponse JSON valide.'
        ) from error

    if not isinstance(result, dict) or result.get('success') is not True:
        raise RuntimeError(
            'La reconnaissance Gemini a échoué ou '
            'la réponse Activepieces est invalide.'
        )

    students = result.get('students')

    if not isinstance(students, list):
        raise RuntimeError(
            'La réponse Gemini ne contient pas de liste students valide.'
        )

    recognized_students = []

    for student in students:

        if not isinstance(student, dict):
            continue

        name = str(student.get('name', '')).strip()

        if not name:
            continue

        uncertain_value = student.get('uncertain', False)

        uncertain = uncertain_value in (
            True, 1, 'true', 'True', 'TRUE'
        )

        recognized_students.append({
            'text': name,
            'uncertain': uncertain
        })

    return recognized_students

# =====================================================
# RUN APPLICATION
# =====================================================

if __name__ == '__main__':
    app.run(debug=True)