import sqlite3
import hashlib
from datetime import datetime

DB_NAME = 'crm.db'

def init_db():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS clients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            phone TEXT,
            email TEXT,
            address TEXT,
            notes TEXT
        )
    ''')

   

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS brigades (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            master_name TEXT,
            phone TEXT
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            client_id INTEGER,
            product_id INTEGER,
            quantity INTEGER,
            order_date TEXT,
            status TEXT,
            visit_date TEXT,
            team_id INTEGER,
            requires_installation BOOLEAN DEFAULT 0,
            notes TEXT,
            closed_date TEXT,
            FOREIGN KEY (client_id) REFERENCES clients (id),
            FOREIGN KEY (team_id) REFERENCES brigades (id)
        )
    ''')

    try:
        cursor.execute("ALTER TABLE orders ADD COLUMN closed_date TEXT")
    except sqlite3.OperationalError:
        pass

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    ''')

    cursor.execute("SELECT * FROM users")
    if not cursor.fetchone():
        default_pass = hashlib.sha256("admin".encode()).hexdigest()
        cursor.execute("INSERT INTO users (username, password) VALUES (?, ?)", ("admin", default_pass))

    conn.commit()
    conn.close()

# ---------- КЛИЕНТЫ ----------
def get_clients_with_order_count():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT clients.id, clients.name, clients.phone, clients.address,
               COUNT(orders.id) as order_count
        FROM clients
        LEFT JOIN orders ON clients.id = orders.client_id
        GROUP BY clients.id
        ORDER BY clients.name
    ''')
    rows = cursor.fetchall()
    conn.close()
    return rows

def add_client(name, phone, address):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        INSERT INTO clients (name, phone, address, email, notes)
        VALUES (?, ?, ?, ?, ?)
    ''', (name, phone, address, "", ""))
    conn.commit()
    conn.close()

def get_client_by_id(client_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, phone, address FROM clients WHERE id=?", (client_id,))
    client = cursor.fetchone()
    conn.close()
    return client

def get_all_clients_simple():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, phone, address FROM clients ORDER BY name")
    clients = cursor.fetchall()
    conn.close()
    return clients

def update_client(client_id, name, phone, address):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE clients SET name = ?, phone = ?, address = ? WHERE id = ?", (name, phone, address, client_id))
    conn.commit()
    conn.close()

# ---------- БРИГАДЫ ----------
def get_all_brigades():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, master_name, phone FROM brigades ORDER BY name")
    rows = cursor.fetchall()
    conn.close()
    return rows

def add_brigade(name, master_name, phone):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("INSERT INTO brigades (name, master_name, phone) VALUES (?, ?, ?)", (name, master_name, phone))
    conn.commit()
    conn.close()

def get_brigades_short():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name FROM brigades ORDER BY name")
    rows = cursor.fetchall()
    conn.close()
    return rows

def get_brigade_by_id(brigade_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, master_name, phone FROM brigades WHERE id = ?", (brigade_id,))
    brigade = cursor.fetchone()
    conn.close()
    return brigade

def update_brigade(brigade_id, name, master_name, phone):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE brigades SET name = ?, master_name = ?, phone = ? WHERE id = ?", (name, master_name, phone, brigade_id))
    conn.commit()
    conn.close()

def delete_brigade(brigade_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM brigades WHERE id = ?", (brigade_id,))
    conn.commit()
    conn.close()

def is_brigade_used(brigade_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM orders WHERE team_id = ?", (brigade_id,))
    count = cursor.fetchone()[0]
    conn.close()
    return count > 0

# ---------- ЗАКАЗЫ ----------
def get_all_orders_with_details():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT 
            orders.id,
            clients.name,
            clients.phone,
            clients.address,
            orders.requires_installation,
            orders.status,
            brigades.name,
            orders.visit_date
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        LEFT JOIN brigades ON orders.team_id = brigades.id
        WHERE orders.status != 'Выполнен'
        ORDER BY orders.order_date DESC
    ''')
    rows = cursor.fetchall()
    conn.close()
    result = []
    for row in rows:
        row_list = list(row)
        row_list[4] = "Да" if row_list[4] else "Нет"
        row_list[6] = row_list[6] if row_list[6] else "—"
        row_list[7] = row_list[7] if row_list[7] else "—"
        result.append(tuple(row_list))
    return result

def search_orders(search_text):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    query = '''
        SELECT 
            orders.id,
            clients.name,
            clients.phone,
            clients.address,
            orders.requires_installation,
            orders.status,
            brigades.name,
            orders.visit_date
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        LEFT JOIN brigades ON orders.team_id = brigades.id
        WHERE orders.status != 'Выполнен'
          AND (orders.id LIKE ? OR clients.name LIKE ? OR clients.phone LIKE ?)
        ORDER BY orders.order_date DESC
    '''
    like = f"%{search_text}%"
    cursor.execute(query, (like, like, like))
    rows = cursor.fetchall()
    conn.close()
    result = []
    for row in rows:
        row_list = list(row)
        row_list[4] = "Да" if row_list[4] else "Нет"
        row_list[6] = row_list[6] if row_list[6] else "—"
        row_list[7] = row_list[7] if row_list[7] else "—"
        result.append(tuple(row_list))
    return result

def create_order(client_id, status, requires_installation, notes, visit_date=None):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    order_date = datetime.now().strftime("%Y-%m-%d")
    cursor.execute('''
        INSERT INTO orders (client_id, order_date, status, visit_date, requires_installation, notes)
        VALUES (?, ?, ?, ?, ?, ?)
    ''', (client_id, order_date, status, visit_date, requires_installation, notes))
    conn.commit()
    conn.close()

def get_order_by_id(order_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT 
            orders.id, 
            orders.client_id, 
            clients.name, 
            clients.phone, 
            clients.address,
            orders.status,
            orders.requires_installation,
            orders.team_id,
            orders.visit_date,
            orders.notes
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        WHERE orders.id = ?
    ''', (order_id,))
    order = cursor.fetchone()
    conn.close()
    return order

def update_order_status(order_id, new_status):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE orders SET status = ? WHERE id = ?", (new_status, order_id))
    if new_status == "Выполнен":
        closed_date = datetime.now().strftime("%Y-%m-%d")
        cursor.execute("UPDATE orders SET closed_date = ? WHERE id = ?", (closed_date, order_id))
    conn.commit()
    conn.close()

def update_order_team(order_id, team_id, visit_date):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE orders SET team_id = ?, visit_date = ? WHERE id = ?", (team_id, visit_date, order_id))
    conn.commit()
    conn.close()

def update_order_notes(order_id, notes):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE orders SET notes = ? WHERE id = ?", (notes, order_id))
    conn.commit()
    conn.close()

def update_order_full(order_id, client_id, requires_installation, notes, visit_date=None, team_id=None, status=None):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    if status is None:
        cursor.execute("SELECT status FROM orders WHERE id=?", (order_id,))
        row = cursor.fetchone()
        status = row[0] if row else "Новый"
    cursor.execute('''
        UPDATE orders
        SET client_id = ?, requires_installation = ?, notes = ?, visit_date = ?, team_id = ?, status = ?
        WHERE id = ?
    ''', (client_id, requires_installation, notes, visit_date, team_id, status, order_id))
    conn.commit()
    conn.close()

def get_orders_by_client(client_id):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT id, status, order_date, visit_date
        FROM orders
        WHERE client_id = ?
        ORDER BY order_date DESC
    ''', (client_id,))
    rows = cursor.fetchall()
    conn.close()
    return rows

def get_closed_orders():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT orders.id, clients.name, clients.phone, orders.order_date, orders.closed_date
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        WHERE orders.status = 'Выполнен'
        ORDER BY orders.closed_date DESC
    ''')
    rows = cursor.fetchall()
    conn.close()
    return rows

def search_closed_orders(search_text):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    query = '''
        SELECT orders.id, clients.name, clients.phone, orders.order_date, orders.closed_date
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        WHERE orders.status = 'Выполнен'
          AND (orders.id LIKE ? OR clients.name LIKE ? OR clients.phone LIKE ?)
        ORDER BY orders.closed_date DESC
    '''
    like = f"%{search_text}%"
    cursor.execute(query, (like, like, like))
    rows = cursor.fetchall()
    conn.close()
    return rows

# ---------- СТАТИСТИКА ----------
def get_total_orders():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM orders")
    count = cursor.fetchone()[0]
    conn.close()
    return count

def get_active_orders():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM orders WHERE status IN ('Новый', 'В работе')")
    count = cursor.fetchone()[0]
    conn.close()
    return count

def get_requires_installation():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM orders WHERE requires_installation = 1 AND status != 'Выполнен'")
    count = cursor.fetchone()[0]
    conn.close()
    return count

def get_today_teams():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM brigades")
    count = cursor.fetchone()[0]
    conn.close()
    return count

def get_recent_orders(limit=5):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute('''
        SELECT orders.id, clients.name, orders.status, orders.order_date
        FROM orders
        JOIN clients ON orders.client_id = clients.id
        ORDER BY orders.order_date DESC
        LIMIT ?
    ''', (limit,))
    rows = cursor.fetchall()
    conn.close()
    return rows

def authenticate_user(username, password):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    hashed = hashlib.sha256(password.encode()).hexdigest()
    cursor.execute("SELECT * FROM users WHERE username=? AND password=?", (username, hashed))
    user = cursor.fetchone()
    conn.close()
    return user is not None