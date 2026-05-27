<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Control de Vencidos - Sistema de Gestión</title>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        :root {
            --primary-color: #0056b3;
            --secondary-color: #28a745;
            --dark-color: #333;
            --light-color: #f8f9fa;
            --border-color: #dee2e6;
        }

        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background-color: #eef2f7;
            margin: 0;
            padding: 0;
            color: var(--dark-color);
        }

        /* Login Screen */
        #login-container {
            width: 100%;
            max-width: 400px;
            margin: 100px auto;
            background: #fff;
            padding: 30px;
            border-radius: 8px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1);
        }

        /* Dashboard Layout */
        #dashboard {
            display: none;
        }

        header {
            background-color: var(--primary-color);
            color: white;
            padding: 15px 30px;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }

        .container {
            max-width: 1455px;
            margin: 30px auto;
            padding: 0 20px;
        }

        .grid {
            display: grid;
            grid-template-columns: 1fr 2.2fr;
            gap: 20px;
        }

        @media (max-width: 992px) {
            .grid { grid-template-columns: 1fr; }
        }

        .card {
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.05);
            margin-bottom: 20px;
        }

        h2 {
            margin-top: 0;
            color: var(--primary-color);
            border-bottom: 2px solid var(--light-color);
            padding-bottom: 10px;
        }

        /* Form & Inputs */
        .form-group {
            margin-bottom: 15px;
        }

        label {
            display: block;
            margin-bottom: 5px;
            font-weight: 600;
        }

        input, select {
            width: 100%;
            padding: 10px;
            border: 1px solid var(--border-color);
            border-radius: 4px;
            box-sizing: border-box;
        }

        button {
            background-color: var(--primary-color);
            color: white;
            border: none;
            padding: 10px 15px;
            border-radius: 4px;
            cursor: pointer;
            font-weight: bold;
            width: 100%;
        }

        button:hover { opacity: 0.9; }
        .btn-danger { background-color: #dc3545; }
        .btn-secondary { background-color: #6c757d; width: auto; }
        .btn-success { background-color: var(--secondary-color); }
        .btn-excel { background-color: #107c41; color: white; margin-bottom: 15px; width: 100%; font-size: 1.05em; padding: 12px; }
        .btn-sharepoint { background-color: #0078d4; color: white; display: inline-block; text-align: center; text-decoration: none; padding: 10px 15px; border-radius: 4px; font-weight: bold; width: 100%; box-sizing: border-box; margin-top: 5px;}
        
        /* Pequeños botones de acción */
        .btn-action { padding: 4px 8px; font-size: 0.85em; width: auto; font-weight: normal; }
        .btn-promote { background-color: #0056b3; }
        .btn-demote { background-color: #6c757d; }
        .btn-delete-item { background-color: #dc3545; color: white; padding: 4px 8px; font-size: 0.85em; width: auto; font-weight: bold; border-radius: 4px; }
        .btn-delete-item:hover { background-color: #c82333; }

        /* Tables */
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 15px;
        }

        th, td {
            padding: 12px;
            text-align: left;
            border-bottom: 1px solid var(--border-color);
            vertical-align: middle;
        }

        th {
            background-color: var(--light-color);
            color: var(--dark-color);
        }

        .badge {
            padding: 4px 8px;
            border-radius: 4px;
            font-size: 0.85em;
            font-weight: bold;
            display: inline-block;
        }
        .badge-admin { background-color: #e3f2fd; color: #0d47a1; }
        .badge-user { background-color: #e8f5e9; color: #1b5e20; }
        .badge-date { background-color: #fff3cd; color: #856404; font-size: 1em; padding: 8px 12px; border: 1px solid #ffeeba; }
        .badge-autor { background-color: #e2e3e5; color: #383d41; font-size: 0.9em; padding: 6px 10px; }
        .badge-sucursal { background-color: #e2f0d9; color: #385723; }
        
        #admin-panel {
            display: none;
        }

        footer {
            text-align: center;
            margin-top: 40px;
            padding: 20px;
            color: #777;
            font-size: 0.85em;
            border-top: 1px solid #e0e0e0;
        }
    </style>
</head>
<body>

    <div id="login-container">
        <h2 style="text-align: center;">Control de Vencidos</h2>
        <div class="form-group">
            <label for="login-user">Usuario:</label>
            <input type="text" id="login-user" placeholder="Ingrese usuario">
        </div>
        <div class="form-group">
            <label for="login-pass">Contraseña:</label>
            <input type="password" id="login-pass" placeholder="Ingrese contraseña">
        </div>
        <button onclick="login()">Iniciar Sesión</button>
        <p id="login-error" style="color: red; text-align: center; margin-top: 10px; font-size: 0.9em;"></p>
    </div>

    <div id="dashboard">
        <header>
            <div>
                <h1 style="margin: 0; font-size: 24px;">Sistema de Control de Vencidos</h1>
                <small>Usuario actual: <span id="current-user-display" style="font-weight: bold;"></span> (<span id="current-role-display"></span>)</small>
            </div>
            <button class="btn-secondary" onclick="logout()">Cerrar Sesión</button>
        </header>

        <div class="container">
            <div class="grid">
                
                <div>
                    <div class="card">
                        <h2>Registrar Producto</h2>
                        <form id="vencidos-form" onsubmit="guardarProducto(event)">
                            <div class="form-group">
                                <label for="prod-sucursal">Sucursal:</label>
                                <input type="text" id="prod-sucursal" list="sucursales-list" required placeholder="Escriba para buscar sucursal (FA01 - FA118)...">
                                <datalist id="sucursales-list">
                                </datalist>
                            </div>
                            <div class="form-group">
                                <label for="prod-name">Producto:</label>
                                <input type="text" id="prod-name" list="productos-list" required placeholder="Escriba para buscar o elija de la lista...">
                                <datalist id="productos-list">
                                </datalist>
                                <small id="total-products-msg" style="color: #666; font-style: italic; display:block; margin-top: 3px;"></small>
                            </div>
                            <div class="form-group">
                                <label for="prod-lab">Proveedor / Viñeta:</label>
                                <select id="prod-lab" required>
                                    <option value="">-- Seleccione Proveedor / Viñeta --</option>
                                    <option value="Leterago">Leterago</option>
                                    <option value="Inpomo">Inpomo</option>
                                    <option value="Proconsumo">Proconsumo</option>
                                    <option value="Dromeinter">Dromeinter</option>
                                    <option value="Andifar">Andifar</option>
                                    <option value="Siman">Siman</option>
                                    <option value="Higeafarma">Higeafarma</option>
                                    <option value="Medilab">Medilab</option>
                                    <option value="ECSA">ECSA</option>
                                    <option value="Unipharm">Unipharm</option>
                                    <option value="DINSULA">DINSULA</option>
                                    <option value="Pharmaetica">Pharmaetica</option>
                                    <option value="AldoUnion">AldoUnion</option>
                                    <option value="DrogUniversal">DrogUniversal</option>
                                    <option value="DrogHasther">DrogHasther</option>
                                    <option value="Drorisa">Drorisa</option>
                                    <option value="Calox">Calox</option>
                                </select>
                            </div>
                            <div class="form-group">
                                <label for="prod-qty">Cantidad:</label>
                                <input type="number" id="prod-qty" min="1" required placeholder="0">
                            </div>
                            <div class="form-group">
                                <label for="prod-date">Fecha de Vencimiento:</label>
                                <input type="date" id="prod-date" required>
                            </div>
                            <button type="submit" class="btn-success">Agregar al Reporte</button>
                        </form>
                    </div>

                    <div id="admin-panel" class="card">
                        <h2>Enlaces en Línea (SharePoint)</h2>
                        <div style="margin-bottom: 20px;">
                            <a href="https://farmavalue-my.sharepoint.com/personal/eduard_hernandez_farmavalue_com/Documents/HTML/" target="_blank" class="btn-sharepoint">📁 Abrir Carpeta en SharePoint</a>
                        </div>

                        <h2>Cargar Catálogo Oficial (.xlsx)</h2>
                        <div style="background-color: #f1f3f5; padding: 12px; border-radius: 6px; margin-bottom: 20px; border: 1px dashed #ced4da;">
                            <small style="display: block; margin-bottom: 8px; color: #495057;">
                                Descarga el archivo <strong>PRODUCTOS.xlsx</strong> de SharePoint, búscalo aquí y el catálogo se actualizará al instante.
                            </small>
                            <input type="file" id="excel-file-input" accept=".xlsx, .xls" style="padding:5px; font-size:0.9em;">
                        </div>

                        <h2>Consolidar Reportes de Equipo (.xlsx)</h2>
                        <div style="background-color: #e8f4fd; padding: 12px; border-radius: 6px; margin-bottom: 20px; border: 1px dashed #0078d4;">
                            <small style="display: block; margin-bottom: 8px; color: #004578;">
                                Sube aquí los archivos de Excel que exporte tu equipo para integrarlos directamente a tu panel global.
                            </small>
                            <input type="file" id="import-team-excel" accept=".xlsx, .xls" style="padding:5px; font-size:0.9em;">
                        </div>

                        <h2>Gestión de Usuarios</h2>
                        <form id="user-form" onsubmit="crearUsuario(event)">
                            <div class="form-group">
                                <label for="new-username">Nuevo Usuario:</label>
                                <input type="text" id="new-username" required>
                            </div>
                            <div class="form-group">
                                <label for="new-password">Contraseña:</label>
                                <input type="password" id="new-password" required placeholder="Asigne una contraseña">
                            </div>
                            <div class="form-group">
                                <label for="new-role">Rol Inicial:</label>
                                <select id="new-role" required>
                                    <option value="User">Usuario Normal</option>
                                    <option value="Admin">Administrador</option>
                                </select>
                            </div>
                            <button type="submit">Crear Usuario</button>
                        </form>

                        <h3 style="margin-top: 25px; font-size: 1.1em;">Usuarios Registrados y Permisos</h3>
                        <table id="users-table">
                            <thead>
                                <tr>
                                    <th>Usuario</th>
                                    <th>Rol</th>
                                    <th>Acción</th>
                                </tr>
                            </thead>
                            <tbody></tbody>
                        </table>
                    </div>
                </div>

                <div>
                    <div id="admin-export-section" style="display: none;">
                        <button onclick="exportarAReporteExcel()" class="btn-excel">📊 Exportar Reporte Completo a Excel (.xlsx)</button>
                    </div>

                    <div class="card">
                        <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid var(--light-color); padding-bottom: 10px; margin-bottom: 15px; flex-wrap: wrap; gap: 10px;">
                            <div>
                                <h2 id="reporte-titulo" style="margin: 0; border: none; padding: 0;">Reporte de Próximos Vencidos</h2>
                                <span class="badge badge-autor" style="margin-top: 5px;">✍️ Autor: <strong>Eduard Hernandez GA</strong></span>
                            </div>
                            <div>
                                <span class="badge badge-date">📅 Fecha de Hoy: <strong id="fecha-actual-header"></strong></span>
                            </div>
                        </div>

                        <div style="overflow-x: auto;">
                            <table id="reporte-table">
                                <thead>
                                    <tr>
                                        <th>Sucursal</th>
                                        <th>Producto</th>
                                        <th>Proveedor / Viñeta</th>
                                        <th>Cantidad</th>
                                        <th>Mes Venc.</th>
                                        <th>Año Venc.</th>
                                        <th>Fecha Venc.</th>
                                        <th>Registrado Por</th>
                                        <th>Registrado El</th>
                                        <th id="th-acciones-reporte" style="display: none;">Acciones</th>
                                    </tr>
                                </thead>
                                <tbody>
                                </tbody>
                            </table>
                        </div>
                    </div>
                </div>

            </div>
        </div>

        <footer>
            Desarrollado por <strong>Eduard Hernandez GA</strong> &copy; 2026. Todos los derechos reservados corporativamente.
        </footer>
    </div>

    <script>
        let listadoProductos = ["Amoxicilina 500mg", "Ibuprofeno 400mg", "Acetaminofén 500mg", "Paracetamol 1g"];

        function desplegarFechaActual() {
            const hoy = new Date();
            document.getElementById('fecha-actual-header').innerText = hoy.toLocaleDateString('es-HN', {
                year: 'numeric', month: '2-digit', day: '2-digit'
            });
        }
        desplegarFechaActual();

        function generarListadoSucursales() {
            const datalistSuc = document.getElementById('sucursales-list');
            datalistSuc.innerHTML = '';
            for (let i = 1; i <= 118; i++) {
                let codigo = "FA" + i.toString().padStart(2, '0');
                const option = document.createElement('option');
                option.value = codigo;
                datalistSuc.appendChild(option);
            }
        }
        generarListadoSucursales();

        function actualizarDatalistEnPantalla() {
            const datalist = document.getElementById('productos-list');
            datalist.innerHTML = '';
            listadoProductos.forEach(producto => {
                const option = document.createElement('option');
                option.value = producto;
                datalist.appendChild(option);
            });
            document.getElementById('total-products-msg').innerText = `Catálogo actual: ${listadoProductos.length} productos listos.`;
        }

        // Lector del Catálogo Base (.xlsx)
        document.getElementById('excel-file-input').addEventListener('change', function(e) {
            const file = e.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = function(evt) {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];
                    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    
                    let productosExtraidos = [];
                    rows.forEach(row => {
                        if (row && row[0]) { 
                            let nombreProd = row[0].toString().trim();
                            if (nombreProd.toLowerCase() !== 'producto' && nombreProd.toLowerCase() !== 'nombre' && nombreProd !== "") {
                                productosExtraidos.push(nombreProd);
                            }
                        }
                    });

                    if(productosExtraidos.length > 0) {
                        listadoProductos = productosExtraidos;
                        localStorage.setItem('catalogo_excel_vencidos', JSON.stringify(listadoProductos));
                        actualizarDatalistEnPantalla();
                        alert(`¡Éxito! Se cargaron ${productosExtraidos.length} productos al catálogo.`);
                    } else {
                        alert("No se encontraron datos en la primera columna.");
                    }
                } catch (error) {
                    alert("Error al leer el archivo Excel.");
                }
            };
            reader.readAsArrayBuffer(file);
        });

        // Lector para consolidar Excels del Equipo
        document.getElementById('import-team-excel').addEventListener('change', function(e) {
            const file = e.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = function(evt) {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];
                    
                    // Mapeo dinámico leyendo los encabezados del archivo cargado
                    const itemsCargados = XLSX.utils.sheet_to_json(worksheet);
                    let listaVencidos = JSON.parse(localStorage.getItem('vencidos')) || [];
                    let contador = 0;

                    itemsCargados.forEach(row => {
                        // Intentar capturar por nombres exactos de columnas mapeadas
                        let sucursal = row["Sucursal"] || "N/A";
                        let producto = row["Producto / Medicamento"] || row["Producto"];
                        let laboratorio = row["Proveedor / Viñeta"] || row["Casa Comercial / Proveedor"] || "";
                        let cantidad = row["Cantidad"] || 0;
                        let fecha = row["Fecha de Vencimiento"] || row["Fecha Venc."];
                        let mes = row["Mes Vencimiento"] || row["Mes Venc."];
                        let anio = row["Año Vencimiento"] || row["Año Venc."];
                        let usuario = row["Registrado Por"] || "Importado";
                        let fechaRegistro = row["Fecha de Registro"] || row["Registrado El"];

                        if (producto && fecha) {
                            listaVencidos.push({
                                id: Date.now() + Math.random(),
                                sucursal, producto, laboratorio, cantidad, fecha, mes, anio, fechaRegistro, usuario
                            });
                            contador++;
                        }
                    });

                    localStorage.setItem('vencidos', JSON.stringify(listaVencidos));
                    actualizarTablaReporte();
                    alert(`¡Consolidación exitosa! Se añadieron ${contador} registros al reporte global.`);
                    document.getElementById('import-team-excel').value = '';
                } catch (error) {
                    alert("Error al parsear el archivo del equipo. Verifique el formato.");
                }
            };
            reader.readAsArrayBuffer(file);
        });

        if (localStorage.getItem('catalogo_excel_vencidos')) {
            listadoProductos = JSON.parse(localStorage.getItem('catalogo_excel_vencidos'));
        }
        actualizarDatalistEnPantalla();

        if (localStorage.getItem('usuarios') === "[]") {
            localStorage.removeItem('usuarios');
        }
        if (!localStorage.getItem('usuarios')) {
            const usuariosIniciales = [
                { usuario: 'admin', contrasena: 'admin123', rol: 'Admin' },
                { usuario: 'empleado', contrasena: '123', rol: 'User' }
            ];
            localStorage.setItem('usuarios', JSON.stringify(usuariosIniciales));
        }
        if (!localStorage.getItem('vencidos')) {
            localStorage.setItem('vencidos', JSON.stringify([]));
        }

        let usuarioActual = null;

        function login() {
            const userIn = document.getElementById('login-user').value.trim();
            const passIn = document.getElementById('login-pass').value;
            const errorDiv = document.getElementById('login-error');

            const usuarios = JSON.parse(localStorage.getItem('usuarios'));
            const cuenta = usuarios.find(u => u.usuario.toLowerCase() === userIn.toLowerCase() && u.contrasena === passIn);

            if (cuenta) {
                usuarioActual = cuenta;
                errorDiv.innerText = '';
                document.getElementById('login-container').style.display = 'none';
                document.getElementById('dashboard').style.display = 'block';
                
                document.getElementById('current-user-display').innerText = cuenta.usuario;
                document.getElementById('current-role-display').innerText = cuenta.rol;

                const tituloReporte = document.getElementById('reporte-titulo');

                if (cuenta.rol === 'Admin') {
                    document.getElementById('admin-panel').style.display = 'block';
                    document.getElementById('admin-export-section').style.display = 'block';
                    document.getElementById('th-acciones-reporte').style.display = 'table-cell';
                    tituloReporte.innerText = "Reporte de Próximos Vencidos (Global)";
                    actualizarTablaUsuarios();
                } else {
                    document.getElementById('admin-panel').style.display = 'none';
                    document.getElementById('admin-export-section').style.display = 'none';
                    document.getElementById('th-acciones-reporte').style.display = 'none';
                    tituloReporte.innerText = "Mis Productos Registrados";
                }

                actualizarTablaReporte();
            } else {
                errorDiv.innerText = 'Usuario o contraseña incorrectos.';
            }
        }

        function logout() {
            usuarioActual = null;
            document.getElementById('login-user').value = '';
            document.getElementById('login-pass').value = '';
            document.getElementById('dashboard').style.display = 'none';
            document.getElementById('login-container').style.display = 'block';
        }

        function guardarProducto(e) {
            e.preventDefault();
            const sucursal = document.getElementById('prod-sucursal').value.trim().toUpperCase();
            const producto = document.getElementById('prod-name').value;
            const laboratorio = document.getElementById('prod-lab').value;
            const cantidad = document.getElementById('prod-qty').value;
            const fecha = document.getElementById('prod-date').value;

            const fechaObj = new Date(fecha + 'T00:00:00');
            const nombreMes = fechaObj.toLocaleString('es-HN', { month: 'long' });
            const mesFormateado = nombreMes.charAt(0).toUpperCase() + nombreMes.slice(1);
            const anioFormateado = fechaObj.getFullYear();

            const hoy = new Date();
            const fechaRegistroTexto = hoy.toLocaleDateString('es-HN', {
                year: 'numeric', month: '2-digit', day: '2-digit'
            });

            const idRegistro = Date.now();

            const listaVencidos = JSON.parse(localStorage.getItem('vencidos'));
            listaVencidos.push({
                id: idRegistro,
                sucursal,
                producto,
                laboratorio,
                cantidad,
                fecha,
                mes: mesFormateado,
                anio: anioFormateado,
                fechaRegistro: fechaRegistroTexto,
                usuario: usuarioActual.usuario
            });

            localStorage.setItem('vencidos', JSON.stringify(listaVencidos));
            
            document.getElementById('vencidos-form').reset();
            generarListadoSucursales();
            actualizarTablaReporte();
        }

        function actualizarTablaReporte() {
            let listaVencidos = JSON.parse(localStorage.getItem('vencidos')) || [];
            const tbody = document.querySelector('#reporte-table tbody');
            tbody.innerHTML = '';

            if (usuarioActual && usuarioActual.rol !== 'Admin') {
                listaVencidos = listaVencidos.filter(item => item.usuario.toLowerCase() === usuarioActual.usuario.toLowerCase());
            }

            listaVencidos.sort((a, b) => new Date(a.fecha) - new Date(b.fecha));

            listaVencidos.forEach(item => {
                const tr = document.createElement('tr');
                
                let sucCelda = item.sucursal || "N/A";
                let mesCelda = item.mes || "N/A";
                let anioCelda = item.anio || "N/A";
                let regCelda = item.fechaRegistro || `<span style="color:#999; font-style:italic;">Previo</span>`;

                let celdaAcciones = '';
                if (usuarioActual && usuarioActual.rol === 'Admin') {
                    const paramBorrado = item.id ? item.id : `"${item.producto}_${item.fecha}"`;
                    celdaAcciones = `<td><button class="btn-delete-item" onclick='eliminarRegistroVencido(${paramBorrado})'>Eliminar</button></td>`;
                }

                tr.innerHTML = `
                    <td><span class="badge badge-sucursal">${sucCelda}</span></td>
                    <td><strong>${item.producto}</strong></td>
                    <td>${item.laboratorio}</td>
                    <td>${item.cantidad}</td>
                    <td><span class="badge" style="background-color: #f1f3f5; color: #495057;">${mesCelda}</span></td>
                    <td><span class="badge" style="background-color: #eef2f7; color: #0056b3;">${anioCelda}</span></td>
                    <td><span style="color: #dc3545; font-weight: bold;">${item.fecha}</span></td>
                    <td><small>${item.usuario}</small></td>
                    <td><small style="color: #666; font-weight: 500;">${regCelda}</small></td>
                    ${celdaAcciones}
                `;
                tbody.appendChild(tr);
            });
        }

        function eliminarRegistroVencido(identificador) {
            let listaVencidos = JSON.parse(localStorage.getItem('vencidos')) || [];
            
            if (confirm("¿Estás seguro de que deseas eliminar permanentemente este producto del reporte?")) {
                if (typeof identificador === 'number') {
                    listaVencidos = listaVencidos.filter(item => item.id !== identificador);
                } else {
                    const datos = identificador.split('_');
                    listaVencidos = listaVencidos.filter(item => !(item.producto === datos[0] && item.fecha === datos[1]));
                }
                
                localStorage.setItem('vencidos', JSON.stringify(listaVencidos));
                actualizarTablaReporte();
            }
        }

        function exportarAReporteExcel() {
            const listaVencidos = JSON.parse(localStorage.getItem('vencidos')) || [];
            
            if (listaVencidos.length === 0) {
                alert("No hay registros en la tabla para exportar actualmente.");
                return;
            }

            const datosFormateados = listaVencidos.map(item => ({
                "Sucursal": item.sucursal || "N/A",
                "Producto / Medicamento": item.producto,
                "Proveedor / Viñeta": item.laboratorio,
                "Cantidad": parseInt(item.cantidad),
                "Mes Vencimiento": item.mes || "N/A",
                "Año Vencimiento": item.anio || "N/A",
                "Fecha de Vencimiento": item.fecha,
                "Registrado Por": item.usuario,
                "Fecha de Registro": item.fechaRegistro || "N/A"
            }));

            const hoja = XLSX.utils.json_to_sheet(datosFormateados);
            const libro = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(libro, hoja, "Vencidos Registrados");
            XLSX.writeFile(libro, `Reporte_Vencidos_Eduard Hernandez GA.xlsx`);
        }

        function crearUsuario(e) {
            e.preventDefault();
            const nuevoUser = document.getElementById('new-username').value.trim();
            const nuevaPass = document.getElementById('new-password').value;
            const nuevoRol = document.getElementById('new-role').value;

            const usuarios = JSON.parse(localStorage.getItem('usuarios'));

            if (usuarios.some(u => u.usuario.toLowerCase() === nuevoUser.toLowerCase())) {
                alert('El usuario ya existe.');
                return;
            }

            usuarios.push({ usuario: nuevoUser, contrasena: nuevaPass, rol: nuevoRol });
            localStorage.setItem('usuarios', JSON.stringify(usuarios));
            
            document.getElementById('user-form').reset();
            actualizarTablaUsuarios();
            alert(`Usuario "${nuevoUser}" creado exitosamente.`);
        }

        function actualizarTablaUsuarios() {
            const usuarios = JSON.parse(localStorage.getItem('usuarios'));
            const tbody = document.querySelector('#users-table tbody');
            tbody.innerHTML = '';

            usuarios.forEach((u, index) => {
                const tr = document.createElement('tr');
                const badgeClass = u.rol === 'Admin' ? 'badge-admin' : 'badge-user';
                
                let botonAccion = '';
                if (u.usuario.toLowerCase() === 'admin') {
                    botonAccion = `<span style="color: #999; font-size: 0.85em; font-style: italic;">Sistema Bloqueado</span>`;
                } else if (u.rol === 'Admin') {
                    botonAccion = `<button class="btn-action btn-demote" onclick="toggleAdminRole(${index})">Quitar Admin</button>`;
                } else {
                    botonAccion = `<button class="btn-action btn-promote" onclick="toggleAdminRole(${index})">Hacer Admin</button>`;
                }

                tr.innerHTML = `
                    <td>${u.usuario}</td>
                    <td><span class="badge ${badgeClass}">${u.rol}</span></td>
                    <td>${botonAccion}</td>
                `;
                tbody.appendChild(tr);
            });
        }

        function toggleAdminRole(index) {
            const usuarios = JSON.parse(localStorage.getItem('usuarios'));
            
            if (usuarios[index].rol === 'Admin') {
                usuarios[index].rol = 'User';
                alert(`Se removieron los permisos de administrador para "${usuarios[index].usuario}".`);
            } else {
                usuarios[index].rol = 'Admin';
                alert(`¡"${usuarios[index].usuario}" ha sido promovido a Administrador con éxito!`);
            }

            localStorage.setItem('usuarios', JSON.stringify(usuarios));
            actualizarTablaUsuarios();
            actualizarTablaReporte();
        }
    </script>
</body>
</html>