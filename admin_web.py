"""
SERVIDOR WEB DE ADMINISTRACIÓN BALGRES
Ejecutar en el servidor: C:\Python34\python.exe admin_web.py
Acceder desde cualquier PC: http://192.0.0.3:5000
"""

import sqlite3
from flask import Flask, render_template_string, request, jsonify
import os

app = Flask(__name__)

# Ruta de la base de datos en el servidor
DB_PATH = r"\\192.0.0.3\Sistemas\SeleccionEtiquetas\produccion_balgres.db"

# Plantilla HTML
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html>
<head>
    <title>Balgres - Administración Remota</title>
    <style>
        body { font-family: Arial; margin: 20px; background: #e8f0f8; }
        h1 { color: #2c3e50; }
        .tab { overflow: hidden; border: 1px solid #ccc; background: #f1f1f1; }
        .tab button { background-color: inherit; float: left; border: none; outline: none; cursor: pointer; padding: 14px 16px; transition: 0.3s; font-size: 17px; }
        .tab button:hover { background-color: #ddd; }
        .tab button.active { background-color: #2ecc71; color: white; }
        .tabcontent { display: none; padding: 20px; border: 1px solid #ccc; border-top: none; background: white; }
        table { width: 100%; border-collapse: collapse; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background-color: #3498db; color: white; }
        tr:nth-child(even) { background-color: #f2f2f2; }
        .btn-add { background: #2ecc71; color: white; padding: 10px 20px; border: none; cursor: pointer; margin: 10px 0; }
        .btn-delete { background: #e74c3c; color: white; padding: 5px 10px; border: none; cursor: pointer; }
        .form-group { margin: 10px 0; }
        .form-group label { display: inline-block; width: 100px; }
        input { padding: 5px; width: 200px; }
        .success { color: green; }
        .error { color: red; }
    </style>
</head>
<body>
    <h1>BALGRES - Administración Remota</h1>
    <p>Base de datos: {{ db_path }}</p>
    
    <div class="tab">
        <button class="tablinks" onclick="openTab(event, 'Productos')" id="defaultOpen">Productos</button>
        <button class="tablinks" onclick="openTab(event, 'Empaques')">Empaques</button>
        <button class="tablinks" onclick="openTab(event, 'Formatos')">Formatos</button>
        <button class="tablinks" onclick="openTab(event, 'Calidades')">Calidades</button>
        <button class="tablinks" onclick="openTab(event, 'Calibres')">Calibres</button>
    </div>

    <div id="Productos" class="tabcontent">
        <h2>Gestión de Productos</h2>
        <div class="form-group">
            <label>Nombre:</label>
            <input type="text" id="prod_nombre" placeholder="Ej: GENEOVA ROSA">
            <label>Formato:</label>
            <input type="text" id="prod_formato" placeholder="Ej: 48X48">
            <label>Código:</label>
            <input type="text" id="prod_codigo" placeholder="Ej: E670101B29">
            <button class="btn-add" onclick="agregarProducto()">Agregar Producto</button>
        </div>
        <div id="prod_result"></div>
        <table id="tabla_productos">
            <tr><th>ID</th><th>Nombre</th><th>Formato</th><th>Código</th><th>Acción</th></tr>
        </table>
    </div>

    <div id="Empaques" class="tabcontent">
        <h2>Gestión de Empaques</h2>
        <div class="form-group">
            <label>Código:</label>
            <input type="text" id="emp_codigo" placeholder="Ej: BA">
            <label>Mtx caja:</label>
            <input type="text" id="emp_mtx" placeholder="Ej: 2.3">
            <label>M/paleta:</label>
            <input type="text" id="emp_mpal" placeholder="Ej: 110.4">
            <label>Cajas/paleta:</label>
            <input type="text" id="emp_cajas_pal" placeholder="Ej: 48">
            <button class="btn-add" onclick="agregarEmpaque()">Agregar Empaque</button>
        </div>
        <div id="emp_result"></div>
        <table id="tabla_empaques">
            <tr><th>Código</th><th>Mtx caja</th><th>M/paleta</th><th>Cajas/paleta</th><th>Acción</th></tr>
        </table>
    </div>

    <div id="Formatos" class="tabcontent">
        <h2>Gestión de Formatos</h2>
        <div class="form-group">
            <label>Formato:</label>
            <input type="text" id="fmt_nombre" placeholder="Ej: 60X60">
            <button class="btn-add" onclick="agregarFormato()">Agregar Formato</button>
        </div>
        <div id="fmt_result"></div>
        <table id="tabla_formatos">
            <tr><th>ID</th><th>Formato</th><th>Acción</th></tr>
        </table>
    </div>

    <div id="Calidades" class="tabcontent">
        <h2>Gestión de Calidades</h2>
        <div class="form-group">
            <label>Calidad:</label>
            <input type="text" id="cal_nombre" placeholder="Ej: E">
            <label>Tono fijo:</label>
            <select id="cal_tono_fijo">
                <option value="0">Variable</option>
                <option value="1">Fijo (50)</option>
            </select>
            <button class="btn-add" onclick="agregarCalidad()">Agregar Calidad</button>
        </div>
        <div id="cal_result"></div>
        <table id="tabla_calidades">
            <tr><th>ID</th><th>Calidad</th><th>Tono Fijo</th><th>Acción</th></tr>
        </table>
    </div>

    <div id="Calibres" class="tabcontent">
        <h2>Gestión de Calibres</h2>
        <div class="form-group">
            <label>Calibre:</label>
            <input type="text" id="cali_nombre" placeholder="Ej: D">
            <button class="btn-add" onclick="agregarCalibre()">Agregar Calibre</button>
        </div>
        <div id="cali_result"></div>
        <table id="tabla_calibres">
            <tr><th>ID</th><th>Calibre</th><th>Acción</th></tr>
        </table>
    </div>

    <script>
        function openTab(evt, tabName) {
            var i, tabcontent, tablinks;
            tabcontent = document.getElementsByClassName("tabcontent");
            for (i = 0; i < tabcontent.length; i++) {
                tabcontent[i].style.display = "none";
            }
            tablinks = document.getElementsByClassName("tablinks");
            for (i = 0; i < tablinks.length; i++) {
                tablinks[i].className = tablinks[i].className.replace(" active", "");
            }
            document.getElementById(tabName).style.display = "block";
            evt.currentTarget.className += " active";
            
            if (tabName === 'Productos') cargarProductos();
            else if (tabName === 'Empaques') cargarEmpaques();
            else if (tabName === 'Formatos') cargarFormatos();
            else if (tabName === 'Calidades') cargarCalidades();
            else if (tabName === 'Calibres') cargarCalibres();
        }

        function cargarProductos() {
            fetch('/api/productos').then(r => r.json()).then(data => {
                let html = '<tr><th>ID</th><th>Nombre</th><th>Formato</th><th>Código</th><th>Acción</th></tr>';
                data.forEach(p => {
                    html += `<tr>
                        <td>${p.id}</td>
                        <td>${p.nombre}</td>
                        <td>${p.formato}</td>
                        <td>${p.codigo || ''}</td>
                        <td><button class="btn-delete" onclick="eliminarProducto(${p.id})">Eliminar</button></td>
                    </tr>`;
                });
                document.getElementById('tabla_productos').innerHTML = html;
            });
        }

        function agregarProducto() {
            const nombre = document.getElementById('prod_nombre').value;
            const formato = document.getElementById('prod_formato').value;
            const codigo = document.getElementById('prod_codigo').value;
            
            fetch('/api/productos', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({nombre, formato, codigo})
            }).then(r => r.json()).then(data => {
                document.getElementById('prod_result').innerHTML = data.ok ? 
                    '<p class="success">✓ Producto agregado</p>' : '<p class="error">✗ Error: ' + data.error + '</p>';
                if (data.ok) {
                    document.getElementById('prod_nombre').value = '';
                    document.getElementById('prod_formato').value = '';
                    document.getElementById('prod_codigo').value = '';
                    cargarProductos();
                }
            });
        }

        function eliminarProducto(id) {
            if (confirm('¿Eliminar este producto?')) {
                fetch('/api/productos/' + id, {method: 'DELETE'}).then(r => r.json()).then(data => {
                    if (data.ok) cargarProductos();
                });
            }
        }

        function cargarEmpaques() {
            fetch('/api/empaques').then(r => r.json()).then(data => {
                let html = '<tr><th>Código</th><th>Mtx caja</th><th>M/paleta</th><th>Cajas/paleta</th><th>Acción</th></tr>';
                data.forEach(e => {
                    html += `<tr>
                        <td>${e.codigo}</td>
                        <td>${e.mtx_caja}</td>
                        <td>${e.metros_x_pal}</td>
                        <td>${e.cajas_por_paleta}</td>
                        <td><button class="btn-delete" onclick="eliminarEmpaque('${e.codigo}')">Eliminar</button></td>
                    </tr>`;
                });
                document.getElementById('tabla_empaques').innerHTML = html;
            });
        }

        function agregarEmpaque() {
            const codigo = document.getElementById('emp_codigo').value;
            const mtx = document.getElementById('emp_mtx').value;
            const mpal = document.getElementById('emp_mpal').value;
            const cajas_pal = document.getElementById('emp_cajas_pal').value;
            
            fetch('/api/empaques', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({codigo, mtx_caja: parseFloat(mtx), metros_x_pal: parseFloat(mpal), cajas_por_paleta: parseInt(cajas_pal)})
            }).then(r => r.json()).then(data => {
                document.getElementById('emp_result').innerHTML = data.ok ? 
                    '<p class="success">✓ Empaque agregado</p>' : '<p class="error">✗ Error: ' + data.error + '</p>';
                if (data.ok) {
                    document.getElementById('emp_codigo').value = '';
                    document.getElementById('emp_mtx').value = '';
                    document.getElementById('emp_mpal').value = '';
                    document.getElementById('emp_cajas_pal').value = '';
                    cargarEmpaques();
                }
            });
        }

        function eliminarEmpaque(codigo) {
            if (confirm('¿Eliminar este empaque?')) {
                fetch('/api/empaques/' + codigo, {method: 'DELETE'}).then(r => r.json()).then(data => {
                    if (data.ok) cargarEmpaques();
                });
            }
        }

        function cargarFormatos() {
            fetch('/api/formatos').then(r => r.json()).then(data => {
                let html = '<tr><th>ID</th><th>Formato</th><th>Acción</th></tr>';
                data.forEach(f => {
                    html += `<tr>
                        <td>${f.id}</td>
                        <td>${f.nombre}</td>
                        <td><button class="btn-delete" onclick="eliminarFormato(${f.id})">Eliminar</button></td>
                    </tr>`;
                });
                document.getElementById('tabla_formatos').innerHTML = html;
            });
        }

        function agregarFormato() {
            const nombre = document.getElementById('fmt_nombre').value;
            fetch('/api/formatos', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({nombre})
            }).then(r => r.json()).then(data => {
                document.getElementById('fmt_result').innerHTML = data.ok ? 
                    '<p class="success">✓ Formato agregado</p>' : '<p class="error">✗ Error: ' + data.error + '</p>';
                if (data.ok) {
                    document.getElementById('fmt_nombre').value = '';
                    cargarFormatos();
                }
            });
        }

        function eliminarFormato(id) {
            if (confirm('¿Eliminar este formato?')) {
                fetch('/api/formatos/' + id, {method: 'DELETE'}).then(r => r.json()).then(data => {
                    if (data.ok) cargarFormatos();
                });
            }
        }

        function cargarCalidades() {
            fetch('/api/calidades').then(r => r.json()).then(data => {
                let html = '<tr><th>ID</th><th>Calidad</th><th>Tono Fijo</th><th>Acción</th></tr>';
                data.forEach(c => {
                    html += `<tr>
                        <td>${c.id}</td>
                        <td>${c.nombre}</td>
                        <td>${c.tono_fijo ? 'Sí' : 'No'}</td>
                        <td><button class="btn-delete" onclick="eliminarCalidad(${c.id})">Eliminar</button></td>
                    </tr>`;
                });
                document.getElementById('tabla_calidades').innerHTML = html;
            });
        }

        function agregarCalidad() {
            const nombre = document.getElementById('cal_nombre').value;
            const tono_fijo = parseInt(document.getElementById('cal_tono_fijo').value);
            fetch('/api/calidades', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({nombre, tono_fijo})
            }).then(r => r.json()).then(data => {
                document.getElementById('cal_result').innerHTML = data.ok ? 
                    '<p class="success">✓ Calidad agregada</p>' : '<p class="error">✗ Error: ' + data.error + '</p>';
                if (data.ok) {
                    document.getElementById('cal_nombre').value = '';
                    cargarCalidades();
                }
            });
        }

        function eliminarCalidad(id) {
            if (confirm('¿Eliminar esta calidad?')) {
                fetch('/api/calidades/' + id, {method: 'DELETE'}).then(r => r.json()).then(data => {
                    if (data.ok) cargarCalidades();
                });
            }
        }

        function cargarCalibres() {
            fetch('/api/calibres').then(r => r.json()).then(data => {
                let html = '<tr><th>ID</th><th>Calibre</th><th>Acción</th></tr>';
                data.forEach(c => {
                    html += `<tr>
                        <td>${c.id}</td>
                        <td>${c.nombre}</td>
                        <td><button class="btn-delete" onclick="eliminarCalibre(${c.id})">Eliminar</button></td>
                    </tr>`;
                });
                document.getElementById('tabla_calibres').innerHTML = html;
            });
        }

        function agregarCalibre() {
            const nombre = document.getElementById('cali_nombre').value;
            fetch('/api/calibres', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify({nombre})
            }).then(r => r.json()).then(data => {
                document.getElementById('cali_result').innerHTML = data.ok ? 
                    '<p class="success">✓ Calibre agregado</p>' : '<p class="error">✗ Error: ' + data.error + '</p>';
                if (data.ok) {
                    document.getElementById('cali_nombre').value = '';
                    cargarCalibres();
                }
            });
        }

        function eliminarCalibre(id) {
            if (confirm('¿Eliminar este calibre?')) {
                fetch('/api/calibres/' + id, {method: 'DELETE'}).then(r => r.json()).then(data => {
                    if (data.ok) cargarCalibres();
                });
            }
        }

        document.getElementById("defaultOpen").click();
    </script>
</body>
</html>
'''

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE, db_path=DB_PATH)

# API REST
@app.route('/api/productos')
def get_productos():
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("SELECT id, nombre, formato, codigo FROM productos ORDER BY nombre")
    productos = [{'id': row[0], 'nombre': row[1], 'formato': row[2], 'codigo': row[3]} for row in cursor.fetchall()]
    conn.close()
    return jsonify(productos)

@app.route('/api/productos', methods=['POST'])
def add_producto():
    data = request.json
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    try:
        cursor.execute("INSERT INTO productos (nombre, formato, codigo) VALUES (?, ?, ?)", 
                      (data['nombre'], data['formato'], data.get('codigo', '')))
        conn.commit()
        conn.close()
        return jsonify({'ok': True})
    except Exception as e:
        conn.close()
        return jsonify({'ok': False, 'error': str(e)})

@app.route('/api/productos/<int:id>', methods=['DELETE'])
def delete_producto(id):
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM productos WHERE id = ?", (id,))
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

# ... (similar para empaques, formatos, calidades, calibres)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=False)