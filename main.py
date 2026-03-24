import os
import sys
import time
import socket
import webbrowser
from threading import Timer
from flask import Flask, request, jsonify
from flask_cors import CORS
from datetime import datetime
from openpyxl import Workbook, load_workbook

# Determine if we are running in a PyInstaller bundle
if getattr(sys, 'frozen', False):
    static_folder = sys._MEIPASS
else:
    static_folder = os.path.dirname(os.path.abspath(__file__))

app = Flask(__name__, static_folder=static_folder, static_url_path='')
# Enable CORS so the local frontend can communicate with the backend
CORS(app)

@app.route('/')
def index():
    return app.send_static_file('index.html')

DB_FILE = 'database.xlsx'

DEFAULT_SHEETS = {
    'Users': ['id', 'name', 'password', 'role', 'createdAt'],
    'Products': ['id', 'name', 'category', 'price', 'stock'],
    'Transactions': ['id', 'type', 'productId', 'quantity', 'totalValue', 'createdAt']
}

def init_db():
    if not os.path.exists(DB_FILE):
        wb = Workbook()
        # Remove default sheet
        if 'Sheet' in wb.sheetnames:
            del wb['Sheet']
            
        for sheet_name, headers in DEFAULT_SHEETS.items():
            ws = wb.create_sheet(title=sheet_name)
            ws.append(headers)
            
        # Add default user
        admin_id = str(int(time.time() * 1000))
        admin_date = datetime.now().isoformat()
        ws_users = wb['Users']
        ws_users.append([admin_id, 'Administrador', 'X24kvd5p', 'admin', admin_date])
        
        wb.save(DB_FILE)
        print("Base de datos creada exitosamente.")

def read_sheet(sheet_name):
    if not os.path.exists(DB_FILE):
        return []
        
    wb = load_workbook(DB_FILE, data_only=True)
    if sheet_name not in wb.sheetnames:
        return []
        
    ws = wb[sheet_name]
    data = []
    headers = []
    
    for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
        if row_idx == 0:
            headers = [str(col) if col is not None else '' for col in row]
        else:
            item = {}
            for col_idx, col_val in enumerate(row):
                if col_idx < len(headers):
                    # Frontend expects strings or numbers, None => ''
                    item[headers[col_idx]] = '' if col_val is None else str(col_val)
            data.append(item)
            
    return data

def write_sheet(sheet_name, data):
    # This function rewrites the specific sheet entirely
    wb = load_workbook(DB_FILE)
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
        
    ws = wb.create_sheet(title=sheet_name)
    headers = DEFAULT_SHEETS.get(sheet_name, [])
    ws.append(headers)
    
    for item in data:
        row = [item.get(h, '') for h in headers]
        ws.append(row)
        
    wb.save(DB_FILE)

# Initialize database at startup
init_db()

# ==========================================
# Generic Collection Endpoints (GET / POST)
# ==========================================
VALID_COLLECTIONS = {
    'users': 'Users',
    'products': 'Products',
    'transactions': 'Transactions'
}

@app.route('/api/<collection>', methods=['GET'])
def get_all(collection):
    if collection not in VALID_COLLECTIONS:
        return jsonify({'error': 'Invalid collection'}), 400
    
    data = read_sheet(VALID_COLLECTIONS[collection])
    if collection == 'users':
        for item in data:
            item.pop('password', None)
            
    return jsonify(data)

@app.route('/api/<collection>', methods=['POST'])
def add_item(collection):
    if collection not in VALID_COLLECTIONS:
        return jsonify({'error': 'Invalid collection'}), 400
    
    sheet = VALID_COLLECTIONS[collection]
    data = read_sheet(sheet)
    item = request.json
    
    if 'id' not in item or not item['id']:
        item['id'] = str(int(time.time() * 1000))
    if 'createdAt' not in item:
        item['createdAt'] = datetime.now().isoformat()
        
    data.append(item)
    write_sheet(sheet, data)
    
    # Do not return password in response
    resp_item = dict(item)
    resp_item.pop('password', None)
    
    return jsonify(resp_item), 201

@app.route('/api/login', methods=['POST'])
def login():
    credentials = request.json
    username = credentials.get('username', '')
    password = credentials.get('password', '')
    users = read_sheet('Users')
    
    for u in users:
        # Case insensitive generic check
        if u.get('name', '').strip().lower() == username.strip().lower() and u.get('password') == password:
            user_data = {k: v for k, v in u.items() if k != 'password'}
            return jsonify({'success': True, 'user': user_data})
            
    return jsonify({'success': False, 'message': 'Credenciales inválidas'}), 401

# ==========================================
# Specific Update/Delete Endpoints
# ==========================================
@app.route('/api/products/<product_id>', methods=['PUT', 'DELETE'])
def modify_product(product_id):
    products = read_sheet('Products')
    
    if request.method == 'DELETE':
        products = [p for p in products if str(p.get('id')) != str(product_id)]
        write_sheet('Products', products)
        return jsonify({'success': True})
        
    if request.method == 'PUT':
        updates = request.json
        for p in products:
            if str(p.get('id')) == str(product_id):
                for k, v in updates.items():
                    p[k] = str(v)
                break
        write_sheet('Products', products)
        return jsonify({'success': True})

@app.route('/api/users/<user_id>', methods=['DELETE'])
def delete_user(user_id):
    users = read_sheet('Users')
    users = [u for u in users if str(u.get('id')) != str(user_id)]
    write_sheet('Users', users)
    return jsonify({'success': True})


def open_browser():
    webbrowser.open_new('http://localhost:5000/')

def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('10.255.255.255', 1))
        IP = s.getsockname()[0]
    except Exception:
        IP = '127.0.0.1'
    finally:
        s.close()
    return IP

if __name__ == '__main__':
    local_ip = get_local_ip()
    print("Iniciando servidor API en http://localhost:5000")
    print("**************************************************")
    print("PARA USAR DESDE EL CELULAR EN LA MISMA RED WI-FI:")
    print("Abre tu navegador en el celular y entra a:")
    print(f"http://{local_ip}:5000")
    print("**************************************************")
    Timer(1.5, open_browser).start()
    app.run(host='0.0.0.0', port=5000)
