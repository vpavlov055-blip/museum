from datetime import datetime
import os
from flask import Flask, flash, redirect, render_template_string, request, session
import pyodbc
from werkzeug.security import check_password_hash, generate_password_hash

app = Flask(__name__)
app.secret_key = 'museum_secret_key_v3'

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILES = [
    f for f in os.listdir(BASE_DIR) if f.lower().endswith(('.accdb', '.mdb'))
]
DB_PATH = os.path.join(BASE_DIR, DB_FILES[0] if DB_FILES else 'Museum.accdb')


def get_db():
  conn_str = (
      r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
      rf'DBQ={DB_PATH};'
  )
  return pyodbc.connect(conn_str, autocommit=True)


def fetch_all(cursor):
  cols = [c[0].lower() for c in cursor.description]
  return [dict(zip(cols, r)) for r in cursor.fetchall()]


def fetch_one(cursor):
  r = cursor.fetchone()
  if not r:
    return None
  cols = [c[0].lower() for c in cursor.description]
  return dict(zip(cols, r))


def init_db():
  conn = get_db()
  cur = conn.cursor()
  tables = [r.table_name.lower() for r in cur.tables(tableType='TABLE')]

  if 'users' not in tables:
    cur.execute("""
            CREATE TABLE users (
                id COUNTER CONSTRAINT PK_users PRIMARY KEY,
                full_name TEXT(150) NOT NULL,
                email TEXT(100) NOT NULL CONSTRAINT UQ_users_email UNIQUE,
                password_hash TEXT(255) NOT NULL
            )
        """)
  if 'exhibitions' not in tables:
    cur.execute("""
            CREATE TABLE exhibitions (
                id COUNTER CONSTRAINT PK_exhibitions PRIMARY KEY,
                title TEXT(200) NOT NULL,
                category TEXT(100) NOT NULL,
                description MEMO NOT NULL,
                price CURRENCY NOT NULL,
                tickets_left LONG NOT NULL
            )
        """)
  if 'tickets' not in tables:
    cur.execute("""
            CREATE TABLE tickets (
                id COUNTER CONSTRAINT PK_tickets PRIMARY KEY,
                user_id LONG NOT NULL CONSTRAINT FK_tickets_users REFERENCES users(id),
                exhibition_id LONG NOT NULL CONSTRAINT FK_tickets_exhibitions REFERENCES exhibitions(id),
                quantity LONG NOT NULL,
                total_price CURRENCY NOT NULL,
                status TEXT(50) NOT NULL,
                created_at DATETIME NOT NULL
            )
        """)

  cur.execute('SELECT COUNT(*) FROM exhibitions')
  if cur.fetchone()[0] == 0:
    cur.executemany(
        'INSERT INTO exhibitions (title, category, description, price,'
        ' tickets_left) VALUES (?, ?, ?, ?, ?)',
        [
            (
                'Основная экспозиция: История края',
                'Постоянный зал',
                (
                    'Археологические находки, предметы быта, старинные карты и'
                    ' документы XVII–XX веков.'
                ),
                300,
                50,
            ),
            (
                'Выставка «Оружейная слава»',
                'Исторический зал',
                (
                    'Уникальная коллекция исторического стрелкового оружия,'
                    ' мундиров и государственных наград.'
                ),
                450,
                30,
            ),
            (
                'Галерея русской живописи XIX века',
                'Художественный зал',
                (
                    'Подлинные полотна пейзажистов и портретистов из закрытых'
                    ' фондов музея.'
                ),
                400,
                25,
            ),
            (
                'Интерактивная экскурсия с гидом',
                'Экскурсия',
                (
                    'Двухчасовая обзорная программа по всем залам с рассказом'
                    ' научного сотрудника.'
                ),
                650,
                15,
            ),
            (
                'Зал природы и палеонтологии',
                'Естествознание',
                (
                    'Редкие минералы региона, диорамы флоры и фауны, кости'
                    ' древних животных.'
                ),
                250,
                40,
            ),
            (
                'Выставка «Советский быт и техника»',
                'Временная выставка',
                (
                    'Ретро-радиоприемники, фотоаппараты, плакаты и интерьер'
                    ' квартиры 1960-х годов.'
                ),
                350,
                35,
            ),
            (
                'Мастер-класс по гончарному делу',
                'Интерактив',
                (
                    'Практическое занятие в ремесленной мастерской музея.'
                    ' Изделие остается участнику.'
                ),
                800,
                10,
            ),
            (
                'Вечерняя программа «Тайны музейных запасников»',
                'Спецпроект',
                (
                    'Закрытый показ редких реставрируемых экспонатов в'
                    ' сопровождении хранителя.'
                ),
                950,
                12,
            ),
        ],
    )
  cur.close()
  conn.close()


BASE_HTML = """
<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <title>ИС Музейного комплекса</title>
    <style>
        body { font-family: 'Segoe UI', Arial, sans-serif; background: #f4f6f9; margin: 0; padding: 0; color: #2c3e50; }
        .nav { background: #1e293b; padding: 16px 40px; color: white; display: flex; justify-content: space-between; align-items: center; }
        .nav a { color: #e2e8f0; text-decoration: none; margin-left: 20px; font-weight: 500; }
        .nav a:hover { color: #38bdf8; }
        .nav a.admin-link { color: #fbbf24; font-weight: bold; }
        .container { max-width: 1050px; margin: 30px auto; padding: 0 20px; }
        .card { background: white; padding: 24px; border-radius: 10px; box-shadow: 0 2px 8px rgba(0,0,0,0.08); margin-bottom: 20px; }
        .hero { background: linear-gradient(135deg, #1e293b 0%, #334155 100%); color: white; padding: 40px; border-radius: 12px; margin-bottom: 25px; }
        .hero h1 { margin-top: 0; font-size: 32px; }
        .hero p { font-size: 16px; line-height: 1.6; color: #cbd5e1; max-width: 750px; }
        .btn { display: inline-block; padding: 10px 20px; background: #2563eb; color: white; text-decoration: none; border-radius: 6px; border: none; cursor: pointer; font-size: 14px; font-weight: 600; }
        .btn:hover { background: #1d4ed8; }
        .btn-success { background: #16a34a; }
        .btn-success:hover { background: #15803d; }
        .alert { padding: 14px; background: #e0f2fe; color: #0369a1; border-left: 4px solid #0284c7; border-radius: 6px; margin-bottom: 20px; }
        input { width: 100%; padding: 10px; margin: 6px 0 16px 0; border: 1px solid #cbd5e1; border-radius: 6px; box-sizing: border-box; }
        table { width: 100%; border-collapse: collapse; background: white; border-radius: 8px; overflow: hidden; }
        th, td { border: 1px solid #e2e8f0; padding: 12px; text-align: left; }
        th { background: #f1f5f9; font-weight: 600; }
        .grid-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
        .grid-3 { display: grid; grid-template-columns: repeat(3, 1fr); gap: 20px; margin-bottom: 25px; }
        .stat-box { background: white; padding: 20px; border-radius: 10px; text-align: center; box-shadow: 0 2px 6px rgba(0,0,0,0.06); }
        .stat-num { font-size: 28px; font-weight: bold; color: #2563eb; }
        .badge { display: inline-block; padding: 4px 10px; font-size: 12px; background: #e2e8f0; color: #334155; border-radius: 20px; margin-bottom: 8px; }
    </style>
</head>
<body>
<div class="nav">
    <div><strong style="font-size: 18px;">ИС «Краеведческий музей»</strong></div>
    <div>
        <a href="/">Главная</a>
        <a href="/packages">Выставки и билеты</a>
        {% if session.get('is_admin') %}
            <a href="/admin" class="admin-link">Панель администратора</a>
            <a href="/logout">Выход (Админ)</a>
        {% elif session.get('user_id') %}
            <a href="/dashboard">Мои билеты ({{ session.get('user_name') }})</a>
            <a href="/logout">Выход</a>
        {% else %}
            <a href="/auth">Вход / Регистрация</a>
        {% endif %}
    </div>
</div>
<div class="container">
    {% with messages = get_flashed_messages() %}
        {% if messages %}
            {% for msg in messages %}<div class="alert">{{ msg }}</div>{% endfor %}
        {% endif %}
    {% endwith %}
    CONTENT_PLACEHOLDER
</div>
</body>
</html>
"""


def render_page(content, **kwargs):
  return render_template_string(
      BASE_HTML.replace('CONTENT_PLACEHOLDER', content), **kwargs
  )
@app.route('/')
def index():
  return render_page("""
        <div class="hero">
            <h1>Информационная система музейного комплекса</h1>
            <p>Добро пожаловать в единую цифровую платформу музея. Здесь вы можете ознакомиться с постоянными экспозициями и временными выставками, забронировать экскурсию с гидом и оформить электронные входные билеты без очереди в кассу.</p>
            <a href="/packages" class="btn btn-success" style="margin-top: 10px;">Смотреть афишу и купить билет</a>
        </div>

        <div class="grid-3">
            <div class="stat-box">
                <div class="stat-num">12 500+</div>
                <div>Подлинных экспонатов в фондах</div>
            </div>
            <div class="stat-box">
                <div class="stat-num">8 залов</div>
                <div>Постоянных и временных выставок</div>
            </div>
            <div class="stat-box">
                <div class="stat-num">Онлайн 24/7</div>
                <div>Мгновенное оформление билетов</div>
            </div>
        </div>

        <div class="grid-2">
            <div class="card">
                <h3>О музейном комплексе</h3>
                <p>Наш музей объединяет исторические, художественные и естественно-научные коллекции региона. Информационная система позволяет в реальном времени отслеживать квоту свободных мест на экскурсии и мастер-классы.</p>
                <p><strong>Льготы:</strong> Для студентов очной формы обучения и школьников действуют специальные программы по Пушкинской карте при предъявлении документа на входе.</p>
            </div>
            <div class="card">
                <h3>Режим работы и контакты</h3>
                <p><strong>Вт – Пт:</strong> с 10:00 до 19:00 (касса до 18:15)</p>
                <p><strong>Сб – Вс:</strong> с 11:00 до 20:00 (касса до 19:15)</p>
                <p><strong>Понедельник:</strong> выходной день (санитарный день)</p>
                <p><strong>Адрес:</strong> ул. Музейная, д. 14 | <strong>Тел.:</strong> +7 (3412) 55-44-33</p>
            </div>
        </div>
    """)


@app.route('/packages')
def packages():
  conn = get_db()
  cur = conn.cursor()
  cur.execute('SELECT * FROM exhibitions')
  items = fetch_all(cur)
  cur.close()
  conn.close()
  return render_page(
      """
        <h2 style="margin-bottom: 5px;">Каталог выставок, экскурсий и программ</h2>
        <p style="color: #64748b; margin-top: 0; margin-bottom: 20px;">Выберите интересующую экспозицию для оформления электронного билета</p>
        <div class="grid-2">
        {% for item in items %}
            <div class="card" style="display: flex; flex-direction: column; justify-content: space-between;">
                <div>
                    <span class="badge">{{ item.category }}</span>
                    <h3 style="margin-top: 5px;">{{ item.title }}</h3>
                    <p style="color: #475569; line-height: 1.5;">{{ item.description }}</p>
                </div>
                <div style="border-top: 1px solid #e2e8f0; padding-top: 15px; margin-top: 15px;">
                    <div style="display: flex; justify-content: space-between; margin-bottom: 12px;">
                        <span><strong>Цена:</strong> {{ "%.1f"|format(item.price) }} руб.</span>
                        <span><strong>Осталось мест:</strong> {{ item.tickets_left }} шт.</span>
                    </div>
                    {% if item.tickets_left > 0 %}
                        <a href="/buy/{{ item.id }}" class="btn btn-success" style="width: 100%; text-align: center; box-sizing: border-box;">Купить билет</a>
                    {% else %}
                        <button class="btn" style="background:#94a3b8; width: 100%;" disabled>Билеты распроданы</button>
                    {% endif %}
                </div>
            </div>
        {% endfor %}
        </div>
    """,
      items=items,
  )


@app.route('/auth', methods=['GET', 'POST'])
def auth():
  if request.method == 'POST':
    action = request.form.get('action')

    if action == 'login':
      email = request.form['email'].strip()
      password = request.form['password']

      if email == 'admin@museum.ru' and password == 'admin123':
        session.clear()
        session['is_admin'] = True
        flash('Вы вошли как администратор музейного комплекса.')
        return redirect('/admin')

      conn = get_db()
      cur = conn.cursor()
      cur.execute('SELECT * FROM users WHERE email = ?', (email,))
      user = fetch_one(cur)
      cur.close()
      conn.close()
      if user and check_password_hash(user['password_hash'], password):
        session.clear()
        session['user_id'] = user['id']
        session['user_name'] = user['full_name']
        return redirect('/dashboard')
      flash('Неверный Email или пароль.')

    elif action == 'register':
      try:
        conn = get_db()
        cur = conn.cursor()
        cur.execute(
            'INSERT INTO users (full_name, email, password_hash) VALUES (?, ?,'
            ' ?)',
            (
                request.form['full_name'],
                request.form['email'].strip(),
                generate_password_hash(request.form['password']),
            ),
        )
        cur.close()
        conn.close()
        flash(
            'Регистрация успешно завершена! Теперь войдите в систему через'
            ' форму слева.'
        )
      except pyodbc.IntegrityError:
        flash('Пользователь с таким Email уже зарегистрирован.')

  return render_page("""
        <div class="grid-2">
            <div class="card">
                <h2>Вход в систему</h2>
                <p style="color: #64748b; font-size: 14px;">Для зарегистрированных посетителей и сотрудников музея</p>
                <form method="POST">
                    <input type="hidden" name="action" value="login">
                    <label>Email</label>
                    <input type="email" name="email" placeholder="example@mail.ru" required>
                    <label>Пароль</label>
                    <input type="password" name="password" placeholder="Введите пароль" required>
                    <button type="submit" class="btn" style="width: 100%;">Войти в кабинет</button>
                </form>
            </div>

            <div class="card">
                <h2>Регистрация нового посетителя</h2>
                <p style="color: #64748b; font-size: 14px;">Создайте аккаунт для покупки и хранения электронных билетов</p>
                <form method="POST">
                    <input type="hidden" name="action" value="register">
                    <label>ФИО посетителя</label>
                    <input type="text" name="full_name" placeholder="Иванов Иван Иванович" required>
                    <label>Email</label>
                    <input type="email" name="email" placeholder="ivanov@mail.ru" required>
                    <label>Придумайте пароль</label>
                    <input type="password" name="password" placeholder="Минимум 6 символов" required>
                    <button type="submit" class="btn btn-success" style="width: 100%;">Зарегистрироваться</button>
                </form>
            </div>
        </div>
    """)


@app.route('/logout')
def logout():
  session.clear()
  return redirect('/')


@app.route('/buy/<int:item_id>', methods=['GET', 'POST'])
def buy(item_id):
  if 'user_id' not in session:
    flash('Для оформления билета необходимо войти или зарегистрироваться.')
    return redirect('/auth')
  conn = get_db()
  cur = conn.cursor()
  cur.execute('SELECT * FROM exhibitions WHERE id = ?', (item_id,))
  item = fetch_one(cur)
  if request.method == 'POST' and item:
    qty = int(request.form['quantity'])
    if qty <= item['tickets_left']:
      total = float(item['price']) * qty
      now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
      cur.execute(
          'INSERT INTO tickets (user_id, exhibition_id, quantity, total_price,'
          ' status, created_at) VALUES (?, ?, ?, ?, ?, ?)',
          (session['user_id'], item_id, qty, total, 'Оплачен', now),
      )
      cur.execute(
          'UPDATE exhibitions SET tickets_left = tickets_left - ? WHERE id = ?',
          (qty, item_id),
      )
      cur.close()
      conn.close()
      flash('Электронный билет успешно оформлен!')
      return redirect('/dashboard')
    else:
      flash('Недостаточно свободных билетов.')
  cur.close()
  conn.close()
  return render_page(
      """
        <div class="card" style="max-width:480px; margin:auto;">
            <h2>Оформление электронного билета</h2>
            <p><strong>Программа:</strong> {{ item.title }}</p>
            <p><strong>Категория:</strong> {{ item.category }}</p>
            <p><strong>Стоимость 1 билета:</strong> {{ "%.1f"|format(item.price) }} руб.</p>
            <form method="POST">
                <label>Количество билетов</label>
                <input type="number" name="quantity" min="1" max="{{ item.tickets_left }}" value="1" required>
                <button type="submit" class="btn btn-success" style="width: 100%;">Подтвердить и оплатить</button>
            </form>
        </div>
    """,
      item=item,
  )

@app.route('/dashboard')
def dashboard():
  if 'user_id' not in session:
    return redirect('/auth')
  conn = get_db()
  cur = conn.cursor()
  cur.execute(
      """
        SELECT tickets.*, exhibitions.title FROM tickets 
        INNER JOIN exhibitions ON tickets.exhibition_id = exhibitions.id 
        WHERE tickets.user_id = ? ORDER BY tickets.id DESC
    """,
      (session['user_id'],),
  )
  orders = fetch_all(cur)
  cur.close()
  conn.close()
  return render_page(
      """
        <h2>Личный кабинет посетителя</h2>
        <p style="color: #64748b;">Здесь отображаются все ваши приобретенные электронные билеты</p>
        <table>
            <tr><th>№ билета</th><th>Выставка / Программа</th><th>Кол-во</th><th>Сумма</th><th>Дата оформления</th><th>Статус</th></tr>
            {% for o in orders %}
            <tr>
                <td><strong>#{{ o.id }}</strong></td>
                <td>{{ o.title }}</td>
                <td>{{ o.quantity }} шт.</td>
                <td>{{ "%.1f"|format(o.total_price) }} руб.</td>
                <td>{{ o.created_at }}</td>
                <td>{{ o.status }}</td>
            </tr>
            {% else %}
            <tr>
                <td colspan="6" style="text-align:center; color:#64748b;">У вас пока нет купленных билетов. Перейдите в раздел «Выставки и билеты».</td>
            </tr>
            {% endfor %}
        </table>
    """,
      orders=orders,
  )


@app.route('/admin', methods=['GET', 'POST'])
def admin():
  if not session.get('is_admin'):
    return redirect('/auth')
  conn = get_db()
  cur = conn.cursor()
  if request.method == 'POST':
    if 'add_item' in request.form:
      cur.execute(
          'INSERT INTO exhibitions (title, category, description, price,'
          ' tickets_left) VALUES (?, ?, ?, ?, ?)',
          (
              request.form['title'],
              request.form['category'],
              request.form['description'],
              float(request.form['price']),
              int(request.form['count']),
          ),
      )
      flash('Новая выставка опубликована в каталоге!')
    elif 'use_ticket' in request.form:
      tid = int(request.form['ticket_id'])
      cur.execute(
          "UPDATE tickets SET status = 'Использован (проход разрешен)' WHERE id"
          ' = ?',
          (tid,),
      )
      flash('Билет погашен на контроле!')
  cur.execute("""
        SELECT tickets.*, users.full_name, exhibitions.title FROM (tickets 
        INNER JOIN users ON tickets.user_id = users.id) 
        INNER JOIN exhibitions ON tickets.exhibition_id = exhibitions.id ORDER BY tickets.id DESC
    """)
  orders = fetch_all(cur)
  cur.close()
  conn.close()
  return render_page(
      """
        <h2>Панель управления ИС Музея</h2>
        <div class="card">
            <h3>Добавить новую экспозицию / мероприятие</h3>
            <form method="POST">
                <input type="hidden" name="add_item" value="1">
                <input type="text" name="title" placeholder="Название выставки" required>
                <input type="text" name="category" placeholder="Категория (например: Выставка, Экскурсия, Мастер-класс)" required>
                <input type="text" name="description" placeholder="Краткое описание экспозиции" required>
                <input type="number" name="price" placeholder="Цена билета (руб.)" required>
                <input type="number" name="count" placeholder="Квота билетов (шт.)" required>
                <button type="submit" class="btn">Опубликовать в каталоге</button>
            </form>
        </div>
        <h3>Реестр проданных билетов</h3>
        <table>
            <tr><th>№</th><th>Посетитель</th><th>Выставка</th><th>Билетов</th><th>Сумма</th><th>Статус</th><th>Контроль входа</th></tr>
            {% for o in orders %}
            <tr>
                <td>#{{ o.id }}</td>
                <td>{{ o.full_name }}</td>
                <td>{{ o.title }}</td>
                <td>{{ o.quantity }}</td>
                <td>{{ "%.1f"|format(o.total_price) }} руб.</td>
                <td>{{ o.status }}</td>
                <td>
                    {% if o.status == 'Оплачен' %}
                    <form method="POST" style="margin:0;">
                        <input type="hidden" name="use_ticket" value="1">
                        <input type="hidden" name="ticket_id" value="{{ o.id }}">
                        <button type="submit" class="btn btn-success">Отметить проход</button>
                    </form>
                    {% else %}—{% endif %}
                </td>
            </tr>
            {% endfor %}
        </table>
    """,
      orders=orders,
  )


if __name__ == '__main__':
  init_db()
  app.run(host='127.0.0.1', port=5050, debug=False, threaded=False)
