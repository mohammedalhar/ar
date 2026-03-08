from flask import Flask, render_template, request, jsonify, session, redirect, url_for
from functools import wraps
import json
import os
from datetime import datetime
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = 'your_secret_key_here_change_in_production'

# إعدادات الملفات
JSON_FILE = 'data/school_data.json'
EXCEL_FILE = 'data/school_data.xlsx'
UPLOAD_FOLDER = 'uploads'

if not os.path.exists('data'):
    os.makedirs('data')
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

# بيانات المستخدمين
USERS = [
    {
        "id": 1,
        "email": "admin@school.com",
        "password": "123456",
        "name": "MOHAMMED MUSLIM",
        "role": "مدير المدرسة",
        "permissions": ["dashboard", "students", "registration", "attendance", "grades", "payments", "reports", "settings"]
    },
    {
        "id": 2,
        "email": "teacher1@school.com",
        "password": "123456",
        "name": "محمد حسن",
        "role": "معلم - اللغة العربية",
        "permissions": ["dashboard", "attendance", "grades"]
    },
    {
        "id": 3,
        "email": "teacher2@school.com",
        "password": "123456",
        "name": "سارة علي",
        "role": "معلمة - الرياضيات",
        "permissions": ["dashboard", "attendance", "grades"]
    },
    {
        "id": 4,
        "email": "registration@school.com",
        "password": "123456",
        "name": "علي محمود",
        "role": "قسم التسجيل",
        "permissions": ["dashboard", "registration"]
    },
    {
        "id": 5,
        "email": "finance@school.com",
        "password": "123456",
        "name": "فاطمة عمر",
        "role": "قسم المالية",
        "permissions": ["dashboard", "payments"]
    }
]

# دوال مساعدة
def load_data():
    """تحميل البيانات من JSON"""
    if os.path.exists(JSON_FILE):
        with open(JSON_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {"students": [], "payments": [], "attendance": [], "grades": []}

def save_data(data):
    """حفظ البيانات في JSON"""
    with open(JSON_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def sync_to_excel():
    """مزامنة البيانات مع Excel"""
    try:
        data = load_data()
        wb = openpyxl.Workbook()
        
        if 'Sheet' in wb.sheetnames:
            wb.remove(wb['Sheet'])
        
        # ورقة الطلاب
        ws = wb.create_sheet("الطلاب")
        ws.append(["الرقم", "الاسم", "الفصل", "الجوال", "البريد", "الرصيد"])
        for i, student in enumerate(data['students'], 1):
            ws.append([i, student['name'], student['grade'], student['phone'], student['email'], student['balance']])
        
        # ورقة الحضور
        ws = wb.create_sheet("الحضور")
        ws.append(["الرقم", "اسم الطالب", "التاريخ", "الحالة"])
        for i, att in enumerate(data['attendance'], 1):
            student = next((s for s in data['students'] if s['id'] == att['studentId']), None)
            if student:
                ws.append([i, student['name'], att['date'], att['status']])
        
        # ورقة الدرجات
        ws = wb.create_sheet("الدرجات")
        ws.append(["الرقم", "اسم الطالب", "المادة", "الدرجة", "التاريخ"])
        for i, grade in enumerate(data['grades'], 1):
            ws.append([i, grade['studentName'], grade['subject'], grade['score'], grade['date']])
        
        # ورقة الأقساط
        ws = wb.create_sheet("الأقساط")
        ws.append(["الرقم", "اسم الطالب", "المبلغ", "التاريخ", "الحالة", "الوصف"])
        for i, payment in enumerate(data['payments'], 1):
            ws.append([i, payment['studentName'], payment['amount'], payment['date'], payment['status'], payment['description']])
        
        wb.save(EXCEL_FILE)
        return True
    except Exception as e:
        print(f"خطأ في المزامنة: {e}")
        return False

def login_required(f):
    """decorator للتحقق من تسجيل الدخول"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

# المسارات
@app.route('/')
def index():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form.get('email')
        password = request.form.get('password')
        
        user = next((u for u in USERS if u['email'] == email and u['password'] == password), None)
        
        if user:
            session['user_id'] = user['id']
            session['user_name'] = user['name']
            session['user_role'] = user['role']
            session['user_email'] = user['email']
            session['permissions'] = user['permissions']
            return redirect(url_for('dashboard'))
        else:
            return render_template('login.html', error='البريد أو كلمة المرور غير صحيح')
    
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/dashboard')
@login_required
def dashboard():
    if 'dashboard' not in session.get('permissions', []):
        return redirect(url_for('login'))
    
    data = load_data()
    
    stats = {
        'students': len(data['students']),
        'pending_payments': sum(p['amount'] for p in data['payments'] if p['status'] == 'غير مدفوع'),
        'paid_payments': sum(p['amount'] for p in data['payments'] if p['status'] == 'مدفوع'),
        'attendance_records': len(data['attendance'])
    }
    
    return render_template('dashboard.html', stats=stats)

@app.route('/students')
@login_required
def students():
    if 'students' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    data = load_data()
    return render_template('students.html', students=data['students'])

@app.route('/registration', methods=['GET', 'POST'])
@login_required
def registration():
    if 'registration' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    if request.method == 'POST':
        data = load_data()
        
        student = {
            'id': len(data['students']) + 1,
            'name': request.form.get('name'),
            'grade': request.form.get('grade'),
            'phone': request.form.get('phone'),
            'email': request.form.get('email'),
            'balance': 0,
            'photo': None
        }
        
        if 'photo' in request.files:
            file = request.files['photo']
            if file and file.filename != '':
                filename = secure_filename(f"student_{student['id']}.jpg")
                file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
                student['photo'] = filename
        
        data['students'].append(student)
        save_data(data)
        sync_to_excel()
        
        return jsonify({'success': True, 'message': 'تم إضافة الطالب بنجاح'})
    
    return render_template('registration.html')

@app.route('/attendance', methods=['GET', 'POST'])
@login_required
def attendance():
    if 'attendance' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    data = load_data()
    
    if request.method == 'POST':
        attendance_data = request.get_json()
        date = attendance_data['date']
        
        # حذف السجلات القديمة للتاريخ
        data['attendance'] = [a for a in data['attendance'] if a['date'] != date]
        
        # إضافة السجلات الجديدة
        for student_id, status in attendance_data['attendance'].items():
            if status != 'لم يسجل':
                data['attendance'].append({
                    'studentId': int(student_id),
                    'date': date,
                    'status': status
                })
        
        save_data(data)
        sync_to_excel()
        
        return jsonify({'success': True})
    
    return render_template('attendance.html', students=data['students'])

@app.route('/grades', methods=['GET', 'POST'])
@login_required
def grades():
    if 'grades' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    data = load_data()
    
    if request.method == 'POST':
        grade_data = request.get_json()
        
        student = next((s for s in data['students'] if s['id'] == grade_data['studentId']), None)
        if student:
            grade = {
                'studentId': student['id'],
                'studentName': student['name'],
                'subject': grade_data['subject'],
                'score': grade_data['score'],
                'date': datetime.now().strftime('%Y-%m-%d')
            }
            data['grades'].append(grade)
            save_data(data)
            sync_to_excel()
            return jsonify({'success': True})
        
        return jsonify({'success': False})
    
    return render_template('grades.html', students=data['students'], grades=data['grades'])

@app.route('/payments', methods=['GET', 'POST'])
@login_required
def payments():
    if 'payments' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    data = load_data()
    
    if request.method == 'POST':
        payment_data = request.get_json()
        
        student = next((s for s in data['students'] if s['id'] == payment_data['studentId']), None)
        if student:
            payment = {
                'id': len(data['payments']) + 1,
                'studentId': student['id'],
                'studentName': student['name'],
                'studentGrade': student['grade'],
                'amount': payment_data['amount'],
                'date': datetime.now().strftime('%Y-%m-%d'),
                'status': 'غير مدفوع',
                'description': payment_data['description']
            }
            data['payments'].append(payment)
            save_data(data)
            sync_to_excel()
            return jsonify({'success': True, 'payment': payment})
        
        return jsonify({'success': False})
    
    return render_template('payments.html', students=data['students'], payments=data['payments'])

@app.route('/api/print-receipt/<int:payment_id>')
@login_required
def print_receipt(payment_id):
    data = load_data()
    payment = next((p for p in data['payments'] if p['id'] == payment_id), None)
    
    if not payment:
        return jsonify({'error': 'لم يتم العثور على القسط'})
    
    student = next((s for s in data['students'] if s['id'] == payment['studentId']), None)
    
    return jsonify({
        'studentName': student['name'],
        'studentGrade': student['grade'],
        'amount': payment['amount'],
        'date': payment['date'],
        'status': payment['status'],
        'description': payment['description']
    })

@app.route('/reports')
@login_required
def reports():
    if 'reports' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    data = load_data()
    return render_template('reports.html', students=data['students'])

@app.route('/api/report/student/<int:student_id>')
@login_required
def report_student(student_id):
    data = load_data()
    student = next((s for s in data['students'] if s['id'] == student_id), None)
    
    if not student:
        return jsonify({'error': 'لم يتم العثور على الطالب'})
    
    student_grades = [g for g in data['grades'] if g['studentId'] == student_id]
    student_attendance = [a for a in data['attendance'] if a['studentId'] == student_id]
    
    return jsonify({
        'student': student,
        'grades': student_grades,
        'attendance': student_attendance
    })

@app.route('/api/export/excel')
@login_required
def export_excel():
    if sync_to_excel():
        return jsonify({'success': True, 'message': 'تم التصدير بنجاح'})
    return jsonify({'success': False, 'message': 'خطأ في التصدير'})

@app.route('/settings')
@login_required
def settings():
    if 'settings' not in session.get('permissions', []):
        return redirect(url_for('dashboard'))
    
    return render_template('settings.html')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
