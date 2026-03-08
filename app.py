import sqlite3
from flask import Flask, render_template, redirect, request, flash, send_from_directory
from werkzeug.exceptions import abort
import os
import pprint
from docx import Document

app = Flask(__name__)
app.config['SECRET_KEY'] = b'my)secret)key'
UPLOAD_FOLDER = 'contracts'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

def get_db_connection():
    conn = sqlite3.connect('database.db')
    conn.row_factory = sqlite3.Row
    return conn

@app.route('/')
def index():
    return redirect("/contracts")

###############
###############
############### Контракты 
###############
###############

@app.route('/contracts')
def contracts():
    """ Страница-список - получение всех контрактов """

    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM contracts, patients, services
        WHERE contracts.patient_id = patients.id_patient and contracts.service_id = services.id_service
    """).fetchall()
    conn.close()
    return render_template('contracts.html', contracts=pos)


def get_contract(item_id):
    """ Получение одного контракта из БД """
    
    conn = get_db_connection()
    item = conn.execute("""SELECT * FROM contracts, patients, services
        WHERE contracts.patient_id = patients.id_patient and contracts.service_id = services.id_service and contracts.id_contract= ?
                        """, (item_id,)).fetchone()
    conn.close()
    if item is None:
        abort(404)
    return item


@app.route('/contract/<int:contract_id>')
def contract(contract_id):
    """ Страница-карточка - 1 контракт """

    pos = get_contract(contract_id)
    return render_template('contract.html', contract=pos)


@app.route('/new_contract', methods=('GET', 'POST'))
def new_contract():
    """ Страница-добавления нового контракта """

    if request.method == 'POST':
        # добавление нового контракта в БД псоле заполнения формы
        try:
            number = request.form['number']
            date = request.form['date']
            start_price = int(request.form['start_price'])
            discount = int(request.form['discount'])
            deal_type = request.form['deal_type']
            finish_price = request.form['finish_price']
            deal_status = 0
            service_id = int(request.form.get('owner'))
            patient_id = int(request.form.get('patient'))
            employee_id = int(request.form.get('employee'))
        except ValueError:
            flash('Некорректные значения')
            service_id = 0
        if not (service_id > 0 and patient_id > 0 and employee_id > 0):
            flash('Не все поля заполнены')
        else:
            if not (number and date and start_price and discount and deal_type):
                flash('Не все поля заполнены')
            else:
                conn = get_db_connection()
                cursor = conn.cursor()
                cursor.execute("INSERT INTO 'contracts' ('number', 'date', 'deal_type', 'start_price', 'discount', 'deal_status', 'finish_price', 'patient_id', 'service_id', 'employee_id')  VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (number, date, deal_type, start_price, discount, deal_status, finish_price, patient_id, service_id, employee_id))
                conn.commit()
                new_contract_id = cursor.lastrowid
                print(new_contract_id)
                conn.close()
                return redirect(f'/contract/{new_contract_id}')
    
    # отрисовка формы        
    conn = get_db_connection()
    pos1 = conn.execute("""SELECT * FROM services""").fetchall()
    pos2 = conn.execute("""SELECT * FROM patients""").fetchall()
    pos3 = conn.execute("""SELECT * FROM employees""").fetchall()
    conn.close()
    return render_template('new_contract.html', services=pos1, patients=pos2, employees=pos3)


@app.route('/generate_contract', methods=('GET', 'POST'))
def generate_contract():
    """ Страница генерации договора """

    # переменные шаблона
    id = int(request.args.get('id_contract'))
    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM contracts, patients, services, employees
            WHERE contracts.patient_id = patients.id_patient and 
                        contracts.service_id = services.id_service and 
                        contracts.employee_id = employees.id_employee and
                        contracts.id_contract= ?
                        """, (id,)).fetchone()
    conn.close()
    contract_params = {
            'PROTOCOL_NUMBER': 'Номер протокола',
            'START_LEAD_TIME': 'Начало приема по времени',
            'END_LEAD_TIME': 'Конец приема по времени',
            'EMPLOYEE_ATTORNEY_POWER': 'Фио сотрудника выдевшего одобрение',
            'PAY_DAY': 'Срок оплаты до...',
            'CONTRACT_END_DATE': 'Договор действует до...',}
    contract_params_auto = {
            'CONTRACT_NUMBER': ['Номер договора', pos['number']],
            'CONTRACT_DATE': ['Дата подписания договора', pos['date']],
            'EMPLOYEE_NAME': ['ФИО поставщика', pos['name']],
            'EMPLOYEE_POSITION': ['Должность сотрудника', pos['position']],
            'PATIENT_NAME': ['ФИО пациента', pos['patient_name']],
            'PATIENT_PASSPORT_NUMBER': ['Номер паспорта пациента', pos['passport_number']],
            'PATIENT_INSURANCE_NUMBER': ['Номер страховки пациента', pos['insurance_number']],
            'SERVICE_NAME': ['Название услуги', pos['service_name']],
            'SERVICE_TYPE': ['Вид услуги', pos['type_service']],
            'SERVICE_DESCRIPTION': ['Описание услуги', pos['description']],
            'FULL_PRICE': ['Цена услуги', pos['finish_price']],}
    
    if request.method == 'POST':
        # создание нового документа
        result_params =  request.form.to_dict()
        create_contract(id, result_params)
        return redirect(f'/contract/{id}')

    # скачивание файла, если он заполнен
    filename = f"договор {pos['number']} от {pos['date']}.docx"
    if os.path.exists(os.path.join('contracts', filename)):
        return send_from_directory(app.config['UPLOAD_FOLDER'], filename, as_attachment=True)
    else:
        # отрисовка формы заполнения
        flash('Договор не сформирован, заполните его')
        return render_template('generate_contract.html', 
                               contract=pos, contract_params=contract_params, auto_params=contract_params_auto)


def create_contract(id, contract_params):
    """ Создание нового документа по шаблону """

    template = os.path.join('contracts', 'contract_template.docx')
    result = os.path.join('contracts', f"договор {contract_params['CONTRACT_NUMBER']} от {contract_params['CONTRACT_DATE']}.docx")
    
    template_doc = Document(template)
    for key, value in contract_params.items():
        for paragraph in template_doc.paragraphs:
            replace_text(paragraph, f'=={key}==', value)
        for table in template_doc.tables:
            replace_text_in_tables(table, key, value)
    template_doc.save(result)


def replace_text(paragraph, key, value):
  """ Работа docx - заполнение параграфов """

  if key in paragraph.text:
    paragraph.text = paragraph.text.replace(key, value)


def replace_text_in_tables(table, key, value):
  """ Работа docx - заполнение таблиц """

  for row in table.rows:
    for cell in row.cells:
      if key in cell.text:
        cell.text = cell.text.replace(key, value)

###############
###############
############### Книги
###############
###############

@app.route('/patients')
def patients():
    """ Страница-список - получение всех книг """

    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM contracts, patients, services
    WHERE contracts.patient_id = patients.id_patient and contracts.service_id = services.id_service
    """).fetchall()
    conn.close()
    return render_template('patients.html', patients=pos)


def get_patient(item_id):
    """ Получение одной книги из БД """

    conn = get_db_connection()
    item = conn.execute("""SELECT * FROM contracts, patients, services
        WHERE contracts.patient_id = patients.id_patient and contracts.service_id = services.id_service and patients.id_patient = ?
                        """, (item_id,)).fetchone()
    conn.close()
    if item is None:
        abort(404)
    return item


@app.route('/patient/<int:patient_id>')
def patient(patient_id):
    """ Страница-карточка - 1 книга """

    pos = get_patient(patient_id)
    return render_template('patient.html', patient=pos)


@app.route('/new_patient', methods=('GET', 'POST'))
def new_patient():
    """ Страница-добавления новой книги """

    if request.method == 'POST':
        # добавление новой книги в БД поле заполнения формы
        patient_name = ", ".join([request.form['patient_name'],

        ]).lstrip(", ")
        try:
            email = str(request.form['email'])
            phone_number = str(request.form['phone_number'])
            passport_number = int(request.form['passport_number'])
            insurance_number = int(request.form['insurance_number'])
            service_id = int(request.form.get('owner'))
        except ValueError:
            flash('Некорректные значения')
            service_id = 0
        if not service_id > 0:
            flash('Не все поля заполнены')
        else:
            if not (patient_name and email and phone_number and passport_number and insurance_number):
                flash('Не все поля заполнены')
            else:
                conn = get_db_connection()
                conn.execute("INSERT INTO 'patients' ('patient_name', 'email', 'phone_number', 'passport_number', 'insurance_number', 'service_id')  VALUES (?, ?, ?, ?, ?, ?)",
                    (patient_name, email, phone_number, passport_number, insurance_number, service_id))
                conn.commit()
                conn.close()
                return redirect('/new_contract')
    
    # отрисовка формы
    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM services""").fetchall()
    conn.close()
    return render_template('new_patient.html', services=pos)

#
# Клиенты 
#

@app.route('/services')
def services():
    """ Страница-список - получение всех клиентов """
    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM services
    """).fetchall()
    conn.close()
    return render_template('services.html', services=pos)


def get_service(item_id):
    """ Получение одного клиента из БД """

    conn = get_db_connection()
    item = conn.execute("""SELECT * FROM contracts, patients, services
        WHERE contracts.service_id = services.id_service and contracts.patient_id = patients.id_patient and services.id_service = ?
                        """, (item_id,)).fetchone()
    conn.close()
    if item is None:
        abort(404)
    return item


@app.route('/service/<int:id_service>')
def service(id_service):
    """ Страница-карточка - 1 клиент """
    pos = get_service(id_service)
    return render_template('service.html', service=pos)

@app.route('/new_service', methods=('GET', 'POST'))
def new_service():
    """ Страница-добавления нового клиента """

    if request.method == 'POST':
        # добавление нового клиента в БД после заполнения формы
        service_name = ", ".join([request.form['service_name'],
         ]).lstrip(", ")
        try:
            description = str(request.form['description'])
            type_service = str(request.form['type_service'])
            recommendations = str(request.form['recommendations'])
        except ValueError:
            flash("Некорректные значения")
        else:
            if not (service_name, description and type_service and recommendations):
                flash('Не все поля заполнены')
            else:
                conn = get_db_connection()
                conn.execute("INSERT INTO services (service_name, description, type_service, recommendations) VALUES (?, ?, ?, ?)",
                             (service_name, description, type_service, recommendations))
                conn.commit()
                conn.close()
                return redirect('/services')

    # отрисовка формы
    return render_template('new_service.html')



#
# Отчеты 
#

@app.route('/reports')
def reports():
    abort(404)

#
# Сотрудники 
#

@app.route('/employees')
def employees():
    """ Страница-список - получение всех сотрудников """
    conn = get_db_connection()
    pos = conn.execute("""SELECT * FROM employees
        """).fetchall()
    conn.close()
    return render_template('employees.html', employees=pos)

def get_employee(item_id):
    """ Получение одного сотрудника из БД """

    conn = get_db_connection()
    item = conn.execute("""SELECT * FROM contracts, patients, employees
        WHERE contracts.employee_id = employees.id_employee and contracts.patient_id = patients.id_patient and employees.id_employee = ?
                        """, (item_id,)).fetchone()
    conn.close()
    if item is None:
        abort(404)
    return item

@app.route('/employee/<int:id_employee>')
def employee(id_employee):
    """ Страница-карточка - 1 сотрудник """
    pos = get_employee(id_employee)
    return render_template('employee.html', employee=pos)
@app.errorhandler(404)
def page_not_found(e):
    return render_template('404.html'), 404

@app.route('/new_employee', methods=('GET', 'POST'))
def new_employee():
    """ Страница-добавления нового сотрудника """

    if request.method == 'POST':
        # добавление нового сотрудника в БД после заполнения формы
        name = ", ".join([request.form['name'],
         ]).lstrip(", ")
        try:
            phone_number =str(request.form['phone_number'])
            email = str(request.form['email'])
            position = str(request.form['position'])
            department = str(request.form['department'])
        except ValueError:
            flash("Некорректные значения")
        else:
            if not (name and phone_number and email and position and department):
                flash('Не все поля заполнены')
            else:
                conn = get_db_connection()
                conn.execute("INSERT INTO employees (name, phone_number, email, position, department) VALUES (?, ?, ?, ?, ?)",
                             (name, phone_number, email, position, department))
                conn.commit()
                conn.close()
                return redirect('/employees')

    # отрисовка формы
    return render_template('new_employee.html')

if __name__ == '__main__':
    app.run()