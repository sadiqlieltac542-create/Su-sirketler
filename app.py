import argparse
import getpass
import hashlib
import html
import io
import os
import secrets
import sqlite3
import time
from contextlib import contextmanager
from email import policy
from email.parser import BytesParser
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from threading import Lock
from urllib.parse import parse_qs, urlsplit

from openpyxl import load_workbook


COMPANIES = ('EAS su', 'Loğman su', 'Xəfif su')
DB = os.environ.get('SU_DB_PATH', 'su.sqlite3')
SESSIONS = {}
LOGIN_ATTEMPTS = {}
SESSION_LOCK = Lock()
HOSTED = os.environ.get('RENDER') == 'true'


@contextmanager
def connect():
    db = sqlite3.connect(DB)
    db.row_factory = sqlite3.Row
    db.execute('PRAGMA foreign_keys=ON')
    try:
        with db:
            yield db
    finally:
        db.close()


def initialize():
    with connect() as db:
        db.executescript("""
        CREATE TABLE IF NOT EXISTS companies(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL);
        CREATE TABLE IF NOT EXISTS users(name TEXT PRIMARY KEY, pass TEXT NOT NULL, role TEXT NOT NULL,
            company INTEGER REFERENCES companies);
        CREATE TABLE IF NOT EXISTS customers(id INTEGER PRIMARY KEY, company INTEGER NOT NULL REFERENCES companies,
            name TEXT NOT NULL, phone TEXT NOT NULL, address TEXT NOT NULL, UNIQUE(company,name,phone,address));
        CREATE TABLE IF NOT EXISTS orders(id INTEGER PRIMARY KEY, company INTEGER NOT NULL REFERENCES companies,
            customer INTEGER NOT NULL REFERENCES customers, quantity INTEGER NOT NULL,
            delivered INTEGER NOT NULL DEFAULT 0);
        CREATE TABLE IF NOT EXISTS cash(id INTEGER PRIMARY KEY, company INTEGER NOT NULL REFERENCES companies,
            label TEXT NOT NULL, cents INTEGER NOT NULL, created TEXT DEFAULT CURRENT_DATE);
        """)
        columns = {row['name'] for row in db.execute('PRAGMA table_info(orders)')}
        if 'driver' not in columns:
            db.execute('ALTER TABLE orders ADD COLUMN driver TEXT REFERENCES users(name)')
        db.execute('CREATE INDEX IF NOT EXISTS orders_driver ON orders(driver, delivered, id)')
        customer_columns = {row['name'] for row in db.execute('PRAGMA table_info(customers)')}
        for column in ('debt', 'containers', 'location', 'price'):
            if column not in customer_columns:
                db.execute(f"ALTER TABLE customers ADD COLUMN {column} TEXT NOT NULL DEFAULT ''")
        db.executemany('INSERT OR IGNORE INTO companies(name) VALUES (?)', [(x,) for x in COMPANIES])


def password_hash(password, salt=None):
    salt = salt or secrets.token_hex(16)
    key = hashlib.scrypt(password.encode(), salt=bytes.fromhex(salt), n=2**14, r=8, p=1)
    return salt + ':' + key.hex()


def esc(value):
    return html.escape(str(value))


def table(columns, rows):
    headings = ''.join(f'<th>{esc(x)}</th>' for x in columns)
    body = ''.join('<tr>' + ''.join(f'<td>{x}</td>' for x in row) + '</tr>' for row in rows)
    return f'<div class="scroll"><table><thead><tr>{headings}</tr></thead><tbody>{body}</tbody></table></div>'


def options(rows):
    return ''.join(f'<option value="{esc(item["id"])}">{esc(item["name"])}</option>' for item in rows)


def driver_select(drivers, current=None):
    choices = ['<option value="">Təyin edilməyib</option>']
    for driver in drivers:
        selected = ' selected' if driver['name'] == current else ''
        name = esc(driver['name'])
        choices.append(f'<option value="{name}"{selected}>{name}</option>')
    return '<label>Sürücü<select name="driver">' + ''.join(choices) + '</select></label>'


def excel_rows(file):
    workbook = load_workbook(io.BytesIO(file), read_only=True, data_only=True)
    try:
        rows = workbook.worksheets[0].values
        headers = [str(cell or '').strip().lower() for cell in next(rows, ())]
        aliases = (('ad soyad', 'ad/soyad', 'ad', 'müştəri', 'müştəri adı'),
                   ('telefon', 'əlaqə', 'nömrə', 'telefon nömrəsi', 'əlaqə nömrəsi'),
                   ('ünvan', 'adres'), ('borc',), ('tara sayı', 'tara sayi', 'hazır tara'),
                   ('konum', 'lokasiya'), ('qiymət',))
        indexes = [next((i for i, cell in enumerate(headers) if cell in names), -1) for names in aliases]
        if -1 in indexes[:3]:
            raise ValueError('Excel-in ilk vərəqində Ad soyad, Telefon və Ünvan sütunları olmalıdır.')
        result = {}
        for row in rows:
            values = tuple(str(row[i] if 0 <= i < len(row) and row[i] is not None else '').strip() for i in indexes)
            if values[0]:
                result.setdefault(values[:3], values)
            if len(result) > 20000:
                raise ValueError('Bir faylda ən çox 20 000 müştəri idxal edilə bilər.')
        if not result:
            raise ValueError('Faylda müştəri sətri tapılmadı.')
        return list(result.values())
    finally:
        workbook.close()


class App(BaseHTTPRequestHandler):
    def setup(self):
        super().setup()
        self.connection.settimeout(30)

    def send(self, body, status=200, cookie=None):
        markup = f'''<!doctype html><html lang="az"><meta charset="utf-8">
        <meta name="viewport" content="width=device-width,initial-scale=1">
        <title>Su şirkətləri</title><style>
        *{{box-sizing:border-box}}body{{margin:0;background:#eef4f8;color:#15293a;font:16px system-ui}}
        header{{background:#123853;color:white;padding:20px max(20px,calc((100% - 1080px)/2));font-weight:700}}
        main{{max-width:1120px;margin:auto;padding:20px}}section{{background:white;padding:20px;margin:16px 0;border-radius:14px}}
        h1,h2{{margin-top:0}}form{{display:flex;flex-wrap:wrap;gap:10px;align-items:end;margin:12px 0}}
        label{{display:grid;gap:5px}}input,select,button{{font:inherit;padding:9px;border:1px solid #8298ab;border-radius:7px;max-width:100%}}
        button{{background:#075f82;color:white;border:0;cursor:pointer}}.scroll{{overflow:auto}}
        table{{width:100%;border-collapse:collapse;text-align:left}}td,th{{padding:9px;border-bottom:1px solid #dae4eb}}
        section{{scroll-margin-top:16px}}.login{{max-width:420px;margin:24px auto;padding:24px}}
        .login form{{display:grid;gap:16px}}.login input,.login button{{width:100%;min-height:48px}}
        .login p{{color:#426178}}.hero{{background:#123853;color:white;border-radius:14px;padding:18px 20px}}
        .hero h1{{margin:0;font-size:1.45rem}}.hero p{{margin:6px 0 0}}
        .hero button{{background:white;color:#123853}}.nav{{display:flex;flex-wrap:wrap;gap:8px;margin:14px 0}}
        .nav a{{display:block;padding:10px 12px;color:#075f82;background:white;border-radius:8px;text-decoration:none;font-weight:650}}
        .delivery{{border:1px solid #dae4eb;border-radius:12px;padding:14px;margin:12px 0}}
        .delivery h3{{margin:6px 0}}.delivery p{{margin:8px 0}}.delivery a{{color:#075f82}}
        @media(max-width:600px){{main{{padding:14px}}section{{padding:16px}}section form label{{width:100%}}section form input:not([type=hidden]),section form select{{width:100%}}button{{min-height:44px}}}}
        </style><header>Su şirkətləri</header><main>{body}</main></html>'''
        self.send_response(status)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('X-Frame-Options', 'DENY')
        self.send_header('Referrer-Policy', 'same-origin')
        if cookie:
            self.send_header('Set-Cookie', cookie)
        self.end_headers()
        self.wfile.write(markup.encode())

    def session(self):
        cookies = SimpleCookie(self.headers.get('Cookie', ''))
        token = cookies.get('session')
        with SESSION_LOCK:
            now = time.monotonic()
            for key, session in list(SESSIONS.items()):
                if session['expires'] <= now:
                    del SESSIONS[key]
            return SESSIONS.get(token.value) if token else None

    def show(self, db, session, message=''):
        notice = f'<p role="status">{esc(message)}</p>' if message else ''
        if not session:
            return self.send(notice + '''<section class="login"><h1>Proqrama giriş</h1>
                <p>İstifadəçi adını və şifrəni daxil et.</p><form method="post" action="/login">
                <label>İstifadəçi adı<input name="name" required autocomplete="username" autocapitalize="none" spellcheck="false" enterkeyhint="next"></label>
                <label>Şifrə<input name="password" type="password" required autocomplete="current-password" enterkeyhint="go"></label>
                <button>Daxil ol</button></form></section>''')
        user = db.execute('SELECT * FROM users WHERE name=?', (session['name'],)).fetchone()
        role = user['role']
        drivers = db.execute("SELECT name FROM users WHERE role='driver' ORDER BY name").fetchall() if role != 'driver' else []
        companies = db.execute('SELECT * FROM companies ORDER BY id').fetchall()
        select = options(companies)
        role_titles = {'admin': 'İdarəçi paneli', 'owner': 'Şirkət paneli', 'driver': 'Sürücü paneli'}
        links = {'admin': [('orders', 'Sifarişlər'), ('accounts', 'Giriş hesabları'),
                           ('import', 'Excel idxalı'), ('companies', 'Şirkətlər')],
                 'owner': [('orders', 'Sifarişlər'), ('new-order', 'Yeni sifariş'),
                           ('customers', 'Müştərilər'), ('cash', 'Kassa')],
                 'driver': [('orders', 'Mənim sifarişlərim')]}
        body = f'<div class="hero"><h1>{role_titles[role]}</h1><p>{esc(user["name"])}</p>'
        body += self.form(session, 'logout', '', 'Çıxış') + '</div>'
        body += '<nav class="nav" aria-label="Bölmələr">' + ''.join(
            f'<a href="#{anchor}">{label}</a>' for anchor, label in links[role]) + '</nav>' + notice
        if role == 'admin':
            body += '<section id="companies"><h2>Şirkətlər və müştəri sayı</h2>'
            counts = {r['company']: r['n'] for r in db.execute('SELECT company, COUNT(*) AS n FROM customers GROUP BY company')}
            owners = db.execute("SELECT name, company FROM users WHERE role='owner' ORDER BY name").fetchall()
            body += table(('Şirkət', 'Müştəri sayı', 'Şirkət sahibinin hesabı'), (
                (esc(x['name']), str(counts.get(x['id'], 0)),
                 esc(', '.join(o['name'] for o in owners if o['company'] == x['id']) or 'Hesab yaradılmayıb'))
                for x in companies))
            body += self.form(session, 'company', '<label>Şirkətin adı<input name="name" required></label>', 'Şirkət əlavə et')
            body += '</section><section id="accounts"><h2>Giriş hesabı yarat</h2>'
            body += self.form(session, 'user', f'''<label>İstifadəçi adı<input name="name" required></label>
                <label>Şifrə<input type="password" name="password" minlength="12" required></label>
                <label>Rol<select name="role"><option value="owner">Şirkət sahibi</option><option value="driver">Sürücü</option></select></label>
                <label>Sahibin şirkəti<select name="company">{select}</select></label>''', 'Hesab yarat')
            body += '</section><section id="import"><h2>Müştəriləri Excel-dən yüklə</h2>'
            body += self.form(session, 'preview', f'''<label>Şirkət<select name="company">{select}</select></label>
                <label>Excel faylı<input type="file" name="file" accept=".xlsx" required></label>''', 'Yoxla', True)
            if 'preview' in session:
                company, filename, rows, new_count, token = session['preview']
                company_name = next(x['name'] for x in companies if x['id'] == company)
                body += f'<p>{esc(company_name)} · {esc(filename)} · {new_count} yeni müştəri</p>'
                body += self.form(session, 'import', f'<input type="hidden" name="preview_token" value="{token}">', 'İdxalı təsdiqlə')
            body += '</section>'
        if role == 'owner':
            company = user['company']
            label = next(x['name'] for x in companies if x['id'] == company)
            customers = db.execute('SELECT * FROM customers WHERE company=? ORDER BY name', (company,)).fetchall()
            body += f'<section id="new-order"><h2>Yeni sifariş · {esc(label)}</h2>'
            if customers:
                body += self.form(session, 'order', f'''<label>Müştəri<select name="customer">{options(customers)}</select></label>
                    <label>Su sayı<input type="number" min="1" name="quantity" required></label>{driver_select(drivers)}''', 'Sifariş əlavə et')
            else:
                body += '<p>Sifariş yaratmaq üçün şirkətin müştəri bazasını idarəçi idxal etməlidir.</p>'
            body += f'</section><section id="customers"><h2>{esc(label)} · Müştərilər ({len(customers)})</h2>'
            if not customers:
                body += '<p>Bu şirkətin bazası boşdur. İdarəçi panelində şirkətə aid Excel idxalını yoxlayın.</p>'
            body += table(('Ad soyad', 'Telefon', 'Ünvan', 'Borc', 'Tara sayı', 'Konum', 'Qiymət'),
                          ([esc(row[x]) for x in ('name','phone','address','debt','containers','location','price')]
                           for row in customers))
            body += '</section><section id="cash"><h2>Kassa və xərclər</h2>'
            entries = db.execute('SELECT * FROM cash WHERE company=? ORDER BY id DESC', (company,)).fetchall()
            body += f'<p>Qalıq {sum(x["cents"] for x in entries)/100:.2f} AZN</p>'
            body += self.form(session, 'cash', '''<label>Açıqlama<input name="name" required></label>
                <label>Növ<select name="kind"><option value="income">Mədaxil</option><option value="expense">Xərc</option></select></label>
                <label>Məbləğ, AZN<input type="number" min="0.01" step="0.01" name="amount" required></label>''', 'Qeyd et')
            body += table(('Tarix', 'Açıqlama', 'Məbləğ'), ((esc(x['created']), esc(x['label']), f'{x["cents"]/100:.2f}') for x in entries))
            body += '</section>'
        query = '''SELECT orders.*,companies.name AS brand,customers.name,phone,address
            FROM orders JOIN companies ON companies.id=orders.company
            JOIN customers ON customers.id=orders.customer AND customers.company=orders.company'''
        filters = {'owner': (' WHERE orders.company=?', (user['company'],)),
                   'driver': (' WHERE orders.driver=?', (user['name'],)),
                   'admin': ('', ())}
        where, arguments = filters[role]
        orders = db.execute(query + where + ' ORDER BY orders.delivered, orders.id DESC', arguments)
        headings = ('Şirkət', 'Müştəri', 'Telefon', 'Ünvan', 'Su sayı', 'Status')
        if role != 'driver':
            headings += ('Sürücü',)
        rows = []
        cards = []
        for order in orders:
            order_id = f'<input type="hidden" name="id" value="{order["id"]}">'
            status = 'Çatdırılıb' if order['delivered'] else 'Gözləyir'
            if role == 'driver' and not order['delivered']:
                status = self.form(session, 'deliver', order_id, 'Çatdırıldı')
            if role == 'driver':
                phone = str(order['phone'])
                dial = ''.join(char for char in phone if char in '0123456789+')
                contact = f'<a href="tel:{esc(dial)}">{esc(phone)}</a>' if dial else esc(phone)
                cards.append(f'''<article class="delivery"><strong>{esc(order['brand'])}</strong>
                    <h3>{esc(order['name'])} · {order['quantity']} su</h3>
                    <p>{esc(order['address'])}</p><p>{contact}</p><div>{status}</div></article>''')
                continue
            row = [esc(order[x]) for x in ('brand','name','phone','address','quantity')] + [status]
            if role != 'driver':
                driver = esc(order['driver'] or 'Təyin edilməyib')
                if not order['delivered'] and drivers:
                    driver = self.form(session, 'assign', order_id + driver_select(drivers, order['driver']), 'Təyinatı saxla')
                row.append(driver)
            rows.append(row)
        title = 'Mənim sifarişlərim' if role == 'driver' else 'Çatdırılma sifarişləri'
        orders_content = ''.join(cards) if role == 'driver' else (table(headings, rows) if rows else '')
        orders_section = f'<section id="orders"><h2>{title}</h2>' + (orders_content or '<p>Sifariş yoxdur.</p>') + '</section>'
        if role == 'admin':
            body = body.replace('<section id="companies">', orders_section + '<section id="companies">', 1)
        else:
            body += orders_section
        self.send(body)

    @staticmethod
    def form(session, action, content, label, upload=False):
        encoding = ' enctype="multipart/form-data"' if upload else ''
        return (f'<form method="post" action="/{action}"{encoding}>'
                f'<input type="hidden" name="csrf" value="{session["csrf"]}">{content}'
                f'<button>{label}</button></form>')

    def do_GET(self):
        path = urlsplit(self.path).path
        if path == '/healthz':
            with connect() as db:
                db.execute('SELECT 1 FROM companies LIMIT 1').fetchone()
            return self.send('OK')
        if path == '/':
            with connect() as db:
                self.show(db, self.session())
        else:
            self.send('Səhifə tapılmadı.', 404)

    def do_POST(self):
        size = int(self.headers.get('Content-Length', 0))
        if not 0 < size <= 5 * 1024 * 1024:
            return self.send('Fayl ən çox 5 MB ola bilər.', 413)
        raw = self.rfile.read(size)
        content_type = self.headers.get('Content-Type', '')
        filename = ''
        if content_type.startswith('multipart/form-data'):
            message = BytesParser(policy=policy.default).parsebytes(
                f'Content-Type: {content_type}\r\n\r\n'.encode() + raw)
            data = {}
            for part in message.iter_parts():
                name = part.get_param('name', header='content-disposition')
                if name == 'file':
                    data[name] = part.get_payload(decode=True)
                    filename = part.get_filename() or ''
                else:
                    data[name] = part.get_content().strip()
        else:
            data = {k: v[0].strip() for k, v in parse_qs(raw.decode()).items()}
        action = urlsplit(self.path).path[1:]
        session = self.session()
        with connect() as db:
            if action == 'login':
                now = time.monotonic()
                key = data.get('name', '')[:120].casefold()
                with SESSION_LOCK:
                    for name, (until, _) in list(LOGIN_ATTEMPTS.items()):
                        if until <= now:
                            del LOGIN_ATTEMPTS[name]
                    until, attempts = LOGIN_ATTEMPTS.get(key, (now + 300, 0))
                    if attempts >= 10 or len(LOGIN_ATTEMPTS) >= 10000:
                        return self.send('Bir neçə dəqiqədən sonra yenidən cəhd edin.', 429)
                    LOGIN_ATTEMPTS[key] = (until, attempts + 1)
                user = db.execute('SELECT * FROM users WHERE name=?', (data.get('name'),)).fetchone()
                if not user or not secrets.compare_digest(user['pass'], password_hash(data.get('password', ''), user['pass'].split(':')[0])):
                    return self.show(db, None, 'İstifadəçi adı və ya şifrə yanlışdır.')
                token = secrets.token_hex(32)
                with SESSION_LOCK:
                    LOGIN_ATTEMPTS.pop(key, None)
                    SESSIONS[token] = {'name': user['name'], 'csrf': secrets.token_hex(24), 'expires': now + 43200}
                self.send_response(303)
                self.send_header('Location', '/')
                secure = '; Secure' if HOSTED else ''
                self.send_header('Set-Cookie', f'session={token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=43200{secure}')
                self.end_headers()
                return
            if not session or not secrets.compare_digest(session['csrf'], data.get('csrf', '')):
                return self.send('Giriş tələb olunur.', 403)
            user = db.execute('SELECT * FROM users WHERE name=?', (session['name'],)).fetchone()
            if action == 'logout':
                with SESSION_LOCK:
                    token = next((key for key in SESSIONS if SESSIONS[key] is session), None)
                    SESSIONS.pop(token, None)
                return self.show(db, None)
            allowed = {'admin': ('company','user','preview','import','assign'),
                       'owner': ('order','cash','assign'), 'driver': ('deliver',)}
            if action not in allowed[user['role']]:
                return self.send('Bu əməliyyat üçün icazə yoxdur.', 403)
            try:
                message = self.change(db, user, session, action, data, filename)
                db.commit()
            except (KeyError, ValueError, sqlite3.IntegrityError) as exc:
                db.rollback()
                message = str(exc) if type(exc) is ValueError else 'Məlumatı yoxlayın. Eyni adla qeyd artıq ola bilər.'
            self.show(db, session, message)

    @staticmethod
    def change(db, user, session, action, data, filename):
        if action == 'company':
            if not data.get('name'):
                raise ValueError('Şirkətin adını daxil edin.')
            db.execute('INSERT INTO companies(name) VALUES (?)', (data['name'],))
        elif action == 'user':
            role = data['role']
            if role not in ('owner','driver') or len(data['password']) < 12:
                raise ValueError('Rol seçin və ən az 12 simvoldan ibarət şifrə yazın.')
            company = int(data['company']) if role == 'owner' else None
            db.execute('INSERT INTO users VALUES (?,?,?,?)', (data['name'], password_hash(data['password']), role, company))
        elif action == 'preview':
            session.pop('preview', None)
            company = int(data['company'])
            if not db.execute('SELECT 1 FROM companies WHERE id=?', (company,)).fetchone():
                raise ValueError('Şirkət tapılmadı.')
            try:
                rows = excel_rows(data['file'])
            except ValueError:
                raise
            except Exception as exc:
                raise ValueError('Excel açıla bilmədi. .xlsx faylı seçin.') from exc
            existing = {tuple(x) for x in db.execute('SELECT name,phone,address FROM customers WHERE company=?', (company,))}
            session['preview'] = company, filename, rows, sum(row[:3] not in existing for row in rows), secrets.token_hex(16)
            return 'Şirkəti və məlumatı yoxlayıb idxalı təsdiqləyin.'
        elif action == 'import':
            with SESSION_LOCK:
                preview = session.get('preview')
                if not preview or not secrets.compare_digest(preview[4], data.get('preview_token', '')):
                    raise ValueError('Son yüklənən Excel faylını yenidən yoxlayın.')
                company, filename, rows, _, _ = session.pop('preview')
            before = db.total_changes
            db.executemany('INSERT OR IGNORE INTO customers(company,name,phone,address,debt,containers,location,price) VALUES (?,?,?,?,?,?,?,?)',
                           [(company, *row) for row in rows])
            return f'{db.total_changes-before} müştəri əlavə olundu.'
        elif action in ('order', 'assign'):
            driver = data.get('driver') or None
            if driver and not db.execute("SELECT 1 FROM users WHERE name=? AND role='driver'", (driver,)).fetchone():
                raise ValueError('Mövcud sürücü hesabını seçin.')
            if action == 'assign':
                where = 'id=? AND delivered=0'
                arguments = (driver, int(data['id']))
                if user['role'] == 'owner':
                    where += ' AND company=?'
                    arguments += (user['company'],)
                result = db.execute('UPDATE orders SET driver=? WHERE ' + where, arguments)
                if not result.rowcount:
                    raise ValueError('Sifariş tapılmadı və ya artıq çatdırılıb.')
                return 'Sürücü təyinatı yadda saxlanıldı.'
            customer, quantity = int(data['customer']), int(data['quantity'])
            if not 1 <= quantity <= 100000 or not db.execute(
                'SELECT 1 FROM customers WHERE id=? AND company=?', (customer, user['company'])
            ).fetchone():
                raise ValueError('Müştərini və su sayını yoxlayın.')
            db.execute('INSERT INTO orders(company,customer,quantity,driver) VALUES (?,?,?,?)',
                       (user['company'],customer,quantity,driver))
        elif action == 'cash':
            from decimal import Decimal, InvalidOperation
            try:
                amount = Decimal(data['amount']) * 100
                if not 1 <= amount <= 1000000000 or amount != amount.to_integral_value():
                    raise ValueError('Məbləği yoxlayın.')
            except InvalidOperation as exc:
                raise ValueError('Məbləği yoxlayın.') from exc
            cents = int(amount)
            if data['kind'] == 'expense':
                cents = -cents
            db.execute('INSERT INTO cash(company,label,cents) VALUES (?,?,?)', (user['company'],data['name'],cents))
        elif action == 'deliver':
            result = db.execute('UPDATE orders SET delivered=1 WHERE id=? AND driver=? AND delivered=0',
                                (int(data['id']), user['name']))
            if not result.rowcount:
                raise ValueError('Sifariş sizə təyin edilməyib və ya artıq çatdırılıb.')
        return 'Yadda saxlanıldı.'


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--port', type=int, default=int(os.environ.get('PORT', '8000')))
    parser.add_argument('--admin', metavar='USERNAME')
    args = parser.parse_args()
    if HOSTED and not os.path.isdir('/var/data'):
        parser.error('Məlumat diski /var/data ünvanında qoşulmalıdır.')
    initialize()
    if args.admin:
        password = getpass.getpass('İdarəçi şifrəsi: ')
        if len(password) < 12:
            parser.error('Şifrə ən az 12 simvoldan ibarət olmalıdır.')
        with connect() as database:
            database.execute('INSERT INTO users VALUES (?,?,?,NULL)', (args.admin, password_hash(password), 'admin'))
    else:
        username = os.environ.get('SU_ADMIN_USERNAME', 'eltac').strip()
        with connect() as database:
            exists = database.execute("SELECT 1 FROM users WHERE role='admin'").fetchone()
            if HOSTED and not exists:
                password = os.environ.get('SU_ADMIN_PASSWORD', '').strip()
                if not username or len(password) < 12:
                    parser.error('SU_ADMIN_PASSWORD ən azı 12 simvol olmalıdır.')
                database.execute('INSERT INTO users VALUES (?,?,?,NULL)', (username,password_hash(password),'admin'))
        host = '0.0.0.0' if HOSTED else '127.0.0.1'
        print(f'Server {host}:{args.port} ünvanında hazırdır.', flush=True)
        ThreadingHTTPServer((host, args.port), App).serve_forever()
