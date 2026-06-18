from flask import Flask, render_template_string, request, flash, redirect, url_for, session
import pandas as pd
import mysql.connector
from mysql.connector import Error
import numpy as np
from werkzeug.utils import secure_filename
import os
import tempfile

app = Flask(__name__)
app.secret_key = 'your_secret_key_here'  # Change this to a secure secret key

# Configure upload folder
UPLOAD_FOLDER = tempfile.gettempdir()
ALLOWED_EXTENSIONS = {'csv', 'xlsx', 'xls'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# ==========================================
# EMBEDDED HTML TEMPLATES (No extra files needed!)
# ==========================================

INDEX_HTML = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel Uploader - Database Connection</title>
    <script src="https://cdn.jsdelivr.net/npm/@tailwindcss/browser@4"></script>
</head>
<body class="bg-gray-50 min-h-screen flex items-center justify-center p-6">
    <div class="bg-white p-8 rounded-xl shadow-md w-full max-w-md">
        <h2 class="text-2xl font-bold text-gray-800 mb-2 text-center">Excel & CSV Uploader</h2>
        <p class="text-gray-500 text-sm text-center mb-6">Connect to your MySQL database to get started</p>

        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="p-4 mb-4 text-sm rounded-lg {% if category == 'success' %}bg-green-50 text-green-700 border border-green-200{% else %}bg-red-50 text-red-700 border border-red-200{% endif %}">
                        {{ message }}
                    </div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <form action="/connect" method="POST" class="space-y-4">
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Database Host</label>
                <input type="text" name="host" value="localhost" required class="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Username</label>
                <input type="text" name="user" value="root" required class="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Password</label>
                <input type="password" name="password" placeholder="••••••••" class="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Database Name</label>
                <input type="text" name="database" placeholder="excel_uploader" required class="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
            </div>
            <button type="submit" class="w-full bg-blue-600 hover:bg-blue-700 text-white font-medium py-2 px-4 rounded-lg transition duration-200 cursor-pointer">
                Connect Database
            </button>
        </form>
    </div>
</body>
</html>
"""

UPLOAD_HTML = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel Uploader - Upload File</title>
    <script src="https://cdn.jsdelivr.net/npm/@tailwindcss/browser@4"></script>
</head>
<body class="bg-gray-50 min-h-screen flex items-center justify-center p-6">
    <div class="bg-white p-8 rounded-xl shadow-md w-full max-w-lg">
        <h2 class="text-2xl font-bold text-gray-800 mb-2 text-center">Upload Data File</h2>
        <p class="text-gray-500 text-sm text-center mb-6">Supported formats: .csv, .xlsx, .xls</p>

        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="p-4 mb-4 text-sm rounded-lg {% if category == 'success' %}bg-green-50 text-green-700 border border-green-200{% else %}bg-red-50 text-red-700 border border-red-200{% endif %}">
                        {{ message }}
                    </div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <form action="/process" method="POST" enctype="multipart/form-data" class="space-y-5">
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Target Table Name</label>
                <input type="text" name="table_name" placeholder="e.g., customer_records" required class="w-full px-3 py-2 border border-gray-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
                <p class="text-xs text-gray-400 mt-1">If the table doesn't exist, it will be automatically created.</p>
            </div>
            <div>
                <label class="block text-sm font-medium text-gray-700 mb-1">Select File</label>
                <input type="file" name="file" accept=".csv, .xlsx, .xls" required class="w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-blue-50 file:text-blue-700 hover:file:bg-blue-100 cursor-pointer">
            </div>
            <div class="pt-2">
                <button type="submit" class="w-full bg-green-600 hover:bg-green-700 text-white font-medium py-2 px-4 rounded-lg transition duration-200 cursor-pointer">
                    Upload & Process Data
                </button>
            </div>
        </form>
    </div>
</body>
</html>
"""

# ==========================================
# DATABASE LOGIC
# ==========================================

class DatabaseManager:
    @staticmethod
    def test_connection(host, user, password, database):
        try:
            conn = mysql.connector.connect(host=host, user=user, password=password, database=database)
            if conn.is_connected():
                conn.close()
                return True
        except Error as e:
            print(f"Error: {e}")
            return False
        return False

    @staticmethod
    def get_mysql_type(dtype):
        if pd.api.types.is_integer_dtype(dtype):
            return 'VARCHAR(255)'
        elif pd.api.types.is_float_dtype(dtype):
            return 'FLOAT'
        elif pd.api.types.is_datetime64_any_dtype(dtype):
            return 'DATETIME'
        elif pd.api.types.is_bool_dtype(dtype):
            return 'BOOLEAN'
        else:
            return 'VARCHAR(255)'

    @staticmethod
    def create_table_and_upload_data(db_config, df, table_name):
        try:
            conn = mysql.connector.connect(**db_config)
            cursor = conn.cursor()

            columns = []
            for column, dtype in df.dtypes.items():
                mysql_type = DatabaseManager.get_mysql_type(dtype)
                clean_column = ''.join(e for e in column if e.isalnum() or e == '_')
                columns.append(f"`{clean_column}` {mysql_type}")

            create_table_query = f"""
            CREATE TABLE IF NOT EXISTS {table_name} (
                id INT AUTO_INCREMENT PRIMARY KEY,
                {', '.join(columns)},
                upload_timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
            cursor.execute(create_table_query)

            df.columns = [''.join(e for e in col if e.isalnum() or e == '_') for col in df.columns]
            columns = ', '.join([f"`{col}`" for col in df.columns])
            placeholders = ', '.join(['%s'] * len(df.columns))
            insert_query = f"INSERT INTO {table_name} ({columns}) VALUES ({placeholders})"
            
            data = [tuple(x) for x in df.replace({np.nan: None}).values]
            cursor.executemany(insert_query, data)
            conn.commit()

            return True, len(data)
        except Error as e:
            return False, str(e)
        finally:
            if 'conn' in locals() and conn.is_connected():
                cursor.close()
                conn.close()

# ==========================================
# ROUTING CONTROLLERS
# ==========================================

@app.route('/')
def index():
    return render_template_string(INDEX_HTML)

@app.route('/connect', methods=['POST'])
def connect():
    host = request.form['host']
    user = request.form['user']
    password = request.form['password']
    database = request.form['database']
    
    if DatabaseManager.test_connection(host, user, password, database):
        session['db_config'] = {'host': host, 'user': user, 'password': password, 'database': database}
        flash('Database connection successful!', 'success')
        return redirect(url_for('upload'))
    else:
        flash('Failed to connect to database. Please check your credentials.', 'error')
        return redirect(url_for('index'))

@app.route('/upload')
def upload():
    if 'db_config' not in session:
        flash('Please connect to database first', 'error')
        return redirect(url_for('index'))
    return render_template_string(UPLOAD_HTML)

@app.route('/process', methods=['POST'])
def process():
    if 'file' not in request.files:
        flash('No file selected', 'error')
        return redirect(url_for('upload'))
    
    file = request.files['file']
    table_name = request.form['table_name']
    
    if file.filename == '':
        flash('No file selected', 'error')
        return redirect(url_for('upload'))

    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        try:
            df = pd.read_csv(filepath) if filename.endswith('.csv') else pd.read_excel(filepath)
            success, result = DatabaseManager.create_table_and_upload_data(session['db_config'], df, table_name)
            os.remove(filepath)

            if success:
                flash(f'Successfully uploaded {result} records to table {table_name}', 'success')
            else:
                flash(f'Error uploading data: {result}', 'error')
        except Exception as e:
            flash(f'Error processing file: {str(e)}', 'error')
            if os.path.exists(filepath):
                os.remove(filepath)
            
        return redirect(url_for('upload'))
    
    flash('Invalid file type. Please upload CSV or Excel files only.', 'error')
    return redirect(url_for('upload'))

if __name__ == '__main__':
    app.run(debug=True)