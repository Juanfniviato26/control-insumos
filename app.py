from flask import Flask, render_template_string, request, jsonify, send_file
import pandas as pd
import os
import io
from datetime import datetime, timedelta

app = Flask(__name__)

# Configuración
EXCEL_FILE = 'control_insumos.xlsx'
PRODUCTIVIDAD_FILE = 'productividad.xlsx'

FORMULARIO_HTML = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Sistema de registro y control de expedientes</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        .container { max-width: 1400px; }
        .form-section { 
            background: #f8f9fa; 
            padding: 25px; 
            margin-bottom: 25px;
            border-radius: 10px;
            border-left: 6px solid #007bff;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .section-title {
            color: #007bff;
            border-bottom: 3px solid #007bff;
            padding-bottom: 15px;
            margin-bottom: 25px;
            font-size: 1.4rem;
            font-weight: bold;
        }
        .required::after {
            content: " *";
            color: red;
            font-weight: bold;
        }
        .alert-custom {
            display: none;
        }
        .nav-brand { font-weight: bold; }
        .form-compact .row {
            margin-bottom: 15px;
        }
        .form-compact label {
            font-size: 0.95rem;
            margin-bottom: 5px;
            font-weight: 500;
        }
        .form-compact .form-control, .form-compact .form-select {
            font-size: 0.95rem;
            padding: 8px 12px;
        }
        .conditional-fields {
            background: #e9ecef;
            padding: 15px;
            border-radius: 5px;
            border-left: 4px solid #ffc107;
            margin-top: 10px;
            display: none;
        }
        .btn-submit {
            font-size: 1.1rem;
            padding: 12px 30px;
        }
    </style>
</head>
<body>
    <nav class="navbar navbar-dark bg-primary">
        <div class="container">
            <span class="navbar-brand mb-0 h1"><i class="fas fa-building"></i> Delegatura para investigaciones administrativas </span>
            <div>
                <a href="/dashboard" class="btn btn-light btn-sm"><i class="fas fa-chart-bar"></i> Dashboard</a>
                <a href="/productividad" class="btn btn-light btn-sm"><i class="fas fa-users"></i> Productividad</a>
                <a href="/ver-datos" class="btn btn-light btn-sm"><i class="fas fa-table"></i> Ver Datos</a>
            </div>
        </div>
    </nav>

    <div class="container mt-4">
        <div class="row">
            <div class="col-12">
                <div class="alert alert-custom" id="alertContainer"></div>

                <form id="dataForm" class="needs-validation" novalidate>
                    
                    <!-- SECCIÓN 1: DETALLES DE LA SOLICITUD DE INVESTIGACIÓN -->
                    <div class="form-section">
                        <h3 class="section-title"><i class="fas fa-file-alt"></i> Detalles de la Solicitud de Investigación</h3>
                        
                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="mes_recepcion" class="form-label required">MES RECEPCIÓN INSUMOS</label>
                                <input type="month" class="form-control" id="mes_recepcion" name="mes_recepcion" required>
                            </div>
                            <div class="col-md-4">
                                <label for="nurc" class="form-label required">NURC</label>
                                <input type="text" class="form-control" id="nurc" name="nurc" required>
                            </div>
                            <div class="col-md-4">
                                <label for="fecha_nurc" class="form-label required">FECHA NURC</label>
                                <input type="date" class="form-control" id="fecha_nurc" name="fecha_nurc" required>
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-6">
                                <label for="dependencia" class="form-label required">DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO</label>
                                <input type="text" class="form-control" id="dependencia" name="dependencia" required>
                            </div>
                            <div class="col-md-6">
                                <label for="vigilado" class="form-label required">VIGILADO</label>
                                <input type="text" class="form-control" id="vigilado" name="vigilado" required>
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-6">
                                <label for="nit_cc" class="form-label required">NIT/CÉDULA</label>
                                <input type="text" class="form-control" id="nit_cc" name="nit_cc" required>
                            </div>
                            <div class="col-md-6">
                                <label for="asunto" class="form-label">ASUNTO/OBSERVACIONES</label>
                                <textarea class="form-control" id="asunto" name="asunto" rows="2"></textarea>
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="macromotivos" class="form-label required">MACROMOTIVOS</label>
                                <select class="form-select" id="macromotivos" name="macromotivos" required>
                                    <option value="">Seleccionar...</option>
                                    <option value="FLUJO DE RECURSOS">FLUJO DE RECURSOS</option>
                                    <option value="ORDEN JUDICIAL">ORDEN JUDICIAL</option>
                                    <option value="PRESTACION DE SERVICIOS DE SALUD">PRESTACION DE SERVICIOS DE SALUD</option>
                                    <option value="IMCUMPLIMIENTO ORDENES DE LA SNS">IMCUMPLIMIENTO ORDENES DE LA SNS</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <label for="fecha_estimada_caducidad" class="form-label required">FECHA ESTIMADA CADUCIDAD</label>
                                <input type="date" class="form-control" id="fecha_estimada_caducidad" name="fecha_estimada_caducidad" required>
                            </div>
                            <div class="col-md-4">
                                <label for="procede_devolucion" class="form-label required">PROCEDE DEVOLUCIÓN</label>
                                <select class="form-select" id="procede_devolucion" name="procede_devolucion" required onchange="toggleDevolucionFields()">
                                    <option value="">Seleccionar...</option>
                                    <option value="SI">SI</option>
                                    <option value="NO">NO</option>
                                </select>
                            </div>
                        </div>

                        <!-- CAMPOS CONDICIONALES PARA DEVOLUCIÓN -->
                        <div class="conditional-fields" id="devolucionFields">
                            <h6 class="text-warning"><i class="fas fa-exclamation-circle"></i> Campos de Devolución</h6>
                            <div class="row form-compact">
                                <div class="col-md-4">
                                    <label for="causales_devolucion" class="form-label required">CAUSALES DEVOLUCIÓN</label>
                                    <input type="text" class="form-control" id="causales_devolucion" name="causales_devolucion">
                                </div>
                                <div class="col-md-4">
                                    <label for="memorando_devolucion" class="form-label required">MEMORANDO DEVOLUCIÓN</label>
                                    <input type="text" class="form-control" id="memorando_devolucion" name="memorando_devolucion">
                                </div>
                                <div class="col-md-4">
                                    <label for="fecha_memorando_devolucion" class="form-label required">FECHA MEMORANDO DEVOLUCIÓN</label>
                                    <input type="date" class="form-control" id="fecha_memorando_devolucion" name="fecha_memorando_devolucion">
                                </div>
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-6">
                                <label for="funcionario_revision" class="form-label required">FUNCIONARIO QUE REVISÓ SOLICITUD</label>
                                <input type="text" class="form-control" id="funcionario_revision" name="funcionario_revision" required>
                            </div>
                            <div class="col-md-6">
                                <label for="fecha_revision_solicitud" class="form-label required">FECHA REVISIÓN SOLICITUD</label>
                                <input type="date" class="form-control" id="fecha_revision_solicitud" name="fecha_revision_solicitud" required>
                            </div>
                        </div>
                    </div>

                    <!-- SECCIÓN 2: DETALLES DEL REPARTO Y ESTADOS OPERATIVOS -->
                    <div class="form-section">
                        <h3 class="section-title"><i class="fas fa-tasks"></i> Detalles del Reparto y Estados Operativos</h3>
                        
                        <div class="row form-compact">
                            <div class="col-md-3">
                                <label for="nro_insumo" class="form-label">NRO-INSUMO</label>
                                <input type="text" class="form-control" id="nro_insumo" name="nro_insumo">
                            </div>
                            <div class="col-md-3">
                                <label for="siad" class="form-label">SIAD</label>
                                <input type="text" class="form-control" id="siad" name="siad">
                            </div>
                            <div class="col-md-3">
                                <label for="motivo_investigacion" class="form-label">MOTIVO DE INVESTIGACIÓN</label>
                                <input type="text" class="form-control" id="motivo_investigacion" name="motivo_investigacion">
                            </div>
                            <div class="col-md-3">
                                <label for="sustanciador" class="form-label">SUSTANCIADOR</label>
                                <input type="text" class="form-control" id="sustanciador" name="sustanciador">
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="fecha_entrega_reparto" class="form-label">FECHA DE ENTREGA DEL REPARTO</label>
                                <input type="date" class="form-control" id="fecha_entrega_reparto" name="fecha_entrega_reparto">
                            </div>
                            <div class="col-md-4">
                                <label for="revisor" class="form-label">REVISOR</label>
                                <input type="text" class="form-control" id="revisor" name="revisor">
                            </div>
                            <div class="col-md-4">
                                <label for="numero_carpetas" class="form-label">NÚMERO DE CARPETAS, FOLIOS Y CD</label>
                                <input type="text" class="form-control" id="numero_carpetas" name="numero_carpetas">
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="etapa" class="form-label">ETAPA</label>
                                <select class="form-select" id="etapa" name="etapa">
                                    <option value="">Seleccionar...</option>
                                    <option value="AVERIGUACION PRELIMINAR">AVERIGUACION PRELIMINAR</option>
                                    <option value="APERTURA">APERTUA</option>
                                    <option value="IMPROCEDENCIA">IMPROCEDENCIA</option>
                                    <option value="PRUEBAS Y ALEGATOS">PRUEBAS Y ALEGATOS</option>
                                    <option value="DECISION">DECISION</option>
                                    <option value="RECURSO">RECURSO</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <label for="etapa_juridica" class="form-label">ETAPA JURÍDICA</label>
                                <select class="form-select" id="etapa_juridica" name="etapa_juridica">
                                    <option value="">Seleccionar...</option>
                                    <option value="PRELIMINAR">PRELIMINAR</option>
                                    <option value="APERTURA">APERTURA</option>
                                    <option value="PRUEBAS Y ALEGATOS">PRUEBAS Y ALEGATOS</option>
                                    <option value="DECISION">DECISION</option>
                                    <option value="RECURSO DE REPOSICION">RECURSO DE REPOSICION</option>
                                    <option value="NULIDAD">NULIDAD</option>
                                    <option value="REVOCATORIA">REVOCATORIA</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <label for="descripcion_etapa" class="form-label">DESCRIPCIÓN ETAPA</label>
                                <input type="text" class="form-control" id="descripcion_etapa" name="descripcion_etapa">
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="direccion_pertenece" class="form-label">DIRECCIÓN A LA QUE PERTENECE</label>
                                <input type="text" class="form-control" id="direccion_pertenece" name="direccion_pertenece">
                            </div>

                        <div class="row form-compact">
                            <div class="col-md-6">
                                <label for="observaciones_generales" class="form-label">OBSERVACIONES GENERALES</label>
                                <textarea class="form-control" id="observaciones_generales" name="observaciones_generales" rows="3"></textarea>
                            </div>
                            <div class="col-md-6">
                                <label for="estado_actual" class="form-label">ESTADO ACTUAL</label>
                                <select class="form-select" id="estado_actual" name="estado_actual">
                                    <option value="">Seleccionar...</option>
                                    <option value="SUSTANCIACION">SUSTANCIACION</option>
                                    <option value="PRIMERA REVISION">PRIMERA REVISION</option>
                                    <option value="PENDIENTE PARA SUSTANCIACION">PENDIENTE PARA SUSTANCIACION</option>
                                    <option value="PENDIENTE PARA REVISION">PENDIENTE PARA REVISION</option>
                                </select>
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-4">
                                <label for="observaciones" class="form-label">OBSERVACIONES</label>
                                <textarea class="form-control" id="observaciones" name="observaciones" rows="2"></textarea>
                            </div>
                            <div class="col-md-4">
                                <label for="archivo_activo" class="form-label">ARCHIVO ACTIVO</label>
                                <select class="form-select" id="archivo_activo" name="archivo_activo">
                                    <option value="">Seleccionar...</option>
                                    <option value="SI">SI</option>
                                    <option value="NO">NO</option>
                                </select>
                            </div>
                            <div class="col-md-4">
                                <label for="proceso" class="form-label">PROCESO</label>
                                <input type="text" class="form-control" id="proceso" name="proceso">
                            </div>
                        </div>

                        <div class="row form-compact">
                            <div class="col-md-3">
                                <label for="meses" class="form-label">MESES</label>
                                <input type="number" class="form-control" id="meses" name="meses">
                            </div>
                            <div class="col-md-3">
                                <label for="caducidad" class="form-label">CADUCIDAD</label>
                                <input type="text" class="form-control" id="caducidad" name="caducidad">
                            </div>
                            <div class="col-md-6">
                                <label for="recurso_otros" class="form-label">RECURSO/OTROS</label>
                                <input type="text" class="form-control" id="recurso_otros" name="recurso_otros">
                            </div>
                        </div>
                    </div>

                    <div class="d-grid gap-2 mt-4">
                        <button type="submit" class="btn btn-success btn-lg btn-submit">
                            <i class="fas fa-save"></i> Guardar Registro
                        </button>
                    </div>
                </form>
            </div>
        </div>
    </div>

    <script>
        // Función para mostrar/ocultar campos de devolución
        function toggleDevolucionFields() {
            const procedeDevolucion = document.getElementById('procede_devolucion').value;
            const devolucionFields = document.getElementById('devolucionFields');
            const camposDevolucion = ['causales_devolucion', 'memorando_devolucion', 'fecha_memorando_devolucion'];
            
            if (procedeDevolucion === 'SI') {
                devolucionFields.style.display = 'block';
                // Hacer obligatorios los campos de devolución
                camposDevolucion.forEach(campo => {
                    document.getElementById(campo).required = true;
                });
            } else {
                devolucionFields.style.display = 'none';
                // Quitar obligatoriedad
                camposDevolucion.forEach(campo => {
                    document.getElementById(campo).required = false;
                });
            }
        }

        // Validación del formulario
        (function () {
            'use strict'
            var forms = document.querySelectorAll('.needs-validation')
            Array.prototype.slice.call(forms).forEach(function (form) {
                form.addEventListener('submit', function (event) {
                    if (!form.checkValidity()) {
                        event.preventDefault()
                        event.stopPropagation()
                    } else {
                        event.preventDefault()
                        enviarFormulario()
                    }
                    form.classList.add('was-validated')
                }, false)
            })
        })()

        function enviarFormulario() {
            const formData = new FormData(document.getElementById('dataForm'));
            const alertContainer = document.getElementById('alertContainer');
            
            // Mostrar loading
            alertContainer.className = 'alert alert-info alert-custom';
            alertContainer.textContent = 'Guardando datos...';
            alertContainer.style.display = 'block';
            
            fetch('/submit', {
                method: 'POST',
                body: formData
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    alertContainer.className = 'alert alert-success alert-custom';
                    alertContainer.textContent = data.success;
                    alertContainer.style.display = 'block';
                    document.getElementById('dataForm').reset();
                    document.getElementById('dataForm').classList.remove('was-validated');
                    document.getElementById('devolucionFields').style.display = 'none';
                    
                    // Ocultar alerta después de 5 segundos
                    setTimeout(() => {
                        alertContainer.style.display = 'none';
                    }, 5000);
                } else if (data.error) {
                    alertContainer.className = 'alert alert-danger alert-custom';
                    alertContainer.textContent = data.error;
                    alertContainer.style.display = 'block';
                }
            })
            .catch(error => {
                alertContainer.className = 'alert alert-danger alert-custom';
                alertContainer.textContent = 'Error de conexión con el servidor';
                alertContainer.style.display = 'block';
            });
        }

        // Establecer fecha actual en algunos campos
        document.getElementById('fecha_nurc').valueAsDate = new Date();
        document.getElementById('fecha_revision_solicitud').valueAsDate = new Date();
        
        // Inicializar estado de campos de devolución
        toggleDevolucionFields();
    </script>
</body>
</html>
'''

DASHBOARD_HTML = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard - Control de Insumos</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
</head>
<body>
    <nav class="navbar navbar-dark bg-primary">
        <div class="container">
            <span class="navbar-brand mb-0 h1"><i class="fas fa-chart-bar"></i> Dashboard</span>
            <div>
                <a href="/" class="btn btn-light btn-sm"><i class="fas fa-edit"></i> Formulario</a>
                <a href="/productividad" class="btn btn-light btn-sm"><i class="fas fa-users"></i> Productividad</a>
                <a href="/ver-datos" class="btn btn-light btn-sm"><i class="fas fa-table"></i> Ver Datos</a>
            </div>
        </div>
    </nav>

    <div class="container mt-4">
        <h2>Resumen de la Delegada</h2>
        
        <div class="row mt-4">
            <div class="col-md-3">
                <div class="card text-white bg-primary mb-3">
                    <div class="card-body">
                        <h5 class="card-title">Total Registros</h5>
                        <h2 class="card-text">{{ total_registros }}</h2>
                    </div>
                </div>
            </div>
            <div class="col-md-3">
                <div class="card text-white bg-warning mb-3">
                    <div class="card-body">
                        <h5 class="card-title">Atención (6 meses)</h5>
                        <h2 class="card-text">{{ alertas_atencion }}</h2>
                    </div>
                </div>
            </div>
            <div class="col-md-3">
                <div class="card text-white bg-danger mb-3">
                    <div class="card-body">
                        <h5 class="card-title">Alta Prioridad (2 meses)</h5>
                        <h2 class="card-text">{{ alertas_alta }}</h2>
                    </div>
                </div>
            </div>
            <div class="col-md-3">
                <div class="card text-white bg-success mb-3">
                    <div class="card-body">
                        <h5 class="card-title">Sin Prioridad</h5>
                        <h2 class="card-text">{{ sin_prioridad }}</h2>
                    </div>
                </div>
            </div>
        </div>

        <div class="row mt-4">
            <div class="col-12">
                <h4>Últimos Registros</h4>
                <div class="table-responsive">
                    <table class="table table-striped">
                        <thead>
                            <tr>
                                <th>N°</th>
                                <th>NURC</th>
                                <th>Vigilado</th>
                                <th>Asunto</th>
                                <th>Estado</th>
                                <th>Alerta</th>
                                <th>Acciones</th>
                            </tr>
                        </thead>
                        <tbody>
                            {% for registro in ultimos_registros %}
                            <tr>
                                <td>{{ registro.get('N°', '') }}</td>
                                <td>{{ registro.get('NURC', '') }}</td>
                                <td>{{ registro.get('VIGILADO', '') }}</td>
                                <td>{{ registro.get('ASUNTO-OBSERVACIONES', '')[:50] }}...</td>
                                <td>{{ registro.get('ESTADO ACTUAL', '') }}</td>
                                <td>
                                    {% if registro.get('ALERTA CADUCIDAD') == 'ALTA PRIORIDAD' %}
                                        <span class="badge bg-danger">ALTA</span>
                                    {% elif registro.get('ALERTA CADUCIDAD') == 'ATENCIÓN' %}
                                        <span class="badge bg-warning">ATENCIÓN</span>
                                    {% else %}
                                        <span class="badge bg-success">NORMAL</span>
                                    {% endif %}
                                </td>
                                <td>
                                    <a href="/ver-datos?edit={{ registro.get('N°', '') }}" class="btn btn-sm btn-warning">
                                        <i class="fas fa-edit"></i>
                                    </a>
                                </td>
                            </tr>
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
'''
VER_DATOS_HTML = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Ver Datos - Control de Insumos</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        .table-responsive { 
            max-height: 80vh;
            overflow-x: auto;
            overflow-y: auto;
        }
        .filter-section { 
            background: #f8f9fa; 
            padding: 15px; 
            border-radius: 5px; 
            margin-bottom: 20px; 
        }
        .btn-action { 
            margin: 2px; 
            font-size: 0.8rem;
        }
        .badge-alerta-alta { background-color: #dc3545; }
        .badge-alerta-atencion { background-color: #ffc107; color: #000; }
        .badge-alerta-normal { background-color: #28a745; }
        .export-buttons { display: flex; gap: 10px; flex-wrap: wrap; }
        .table th {
            background-color: #343a40;
            color: white;
            position: sticky;
            top: 0;
            font-size: 0.85rem;
            white-space: nowrap;
        }
        .table td {
            font-size: 0.8rem;
            white-space: nowrap;
        }
        .campo-pequeno { max-width: 100px; }
        .campo-mediano { max-width: 150px; }
        .campo-grande { max-width: 200px; }
        .texto-truncado {
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            max-width: 150px;
        }
        .sticky-col {
            position: sticky;
            left: 0;
            background-color: white;
            z-index: 1;
            box-shadow: 2px 0 5px rgba(0,0,0,0.1);
        }
        .sticky-actions {
            position: sticky;
            right: 0;
            background-color: white;
            z-index: 1;
            box-shadow: -2px 0 5px rgba(0,0,0,0.1);
        }
    </style>
</head>
<body>
    <nav class="navbar navbar-dark bg-primary">
        <div class="container-fluid">
            <span class="navbar-brand mb-0 h1"><i class="fas fa-table"></i> Todos los Registros - Vista Completa</span>
            <div>
                <a href="/" class="btn btn-light btn-sm"><i class="fas fa-edit"></i> Nuevo Registro</a>
                <a href="/productividad" class="btn btn-light btn-sm"><i class="fas fa-users"></i> Productividad</a>
                <a href="/dashboard" class="btn btn-light btn-sm"><i class="fas fa-chart-bar"></i> Dashboard</a>
            </div>
        </div>
    </nav>

    <div class="container-fluid mt-4">
        <div class="d-flex justify-content-between align-items-center mb-3">
            <h2>Registros Completos</h2>
            <div class="export-buttons">
                <a href="/descargar-excel" class="btn btn-success btn-sm">
                    <i class="fas fa-download"></i> Excel Completo
                </a>
                <a href="/exportar-excel?{{ request.query_string.decode() }}" class="btn btn-info btn-sm">
                    <i class="fas fa-filter"></i> Excel Filtrado
                </a>
                <button class="btn btn-secondary btn-sm" onclick="location.reload()">
                    <i class="fas fa-sync"></i> Actualizar
                </button>
            </div>
        </div>
        
        <!-- Filtros de Búsqueda -->
        <div class="filter-section">
            <h5><i class="fas fa-filter"></i> Filtros de Búsqueda</h5>
            <form id="filterForm" class="row g-2">
                <div class="col-md-2">
                    <label for="filter_siad" class="form-label">SIAD</label>
                    <input type="text" class="form-control" id="filter_siad" name="filter_siad" placeholder="Número SIAD">
                </div>
                <div class="col-md-2">
                    <label for="filter_insumo" class="form-label">INSUMO</label>
                    <input type="text" class="form-control" id="filter_insumo" name="filter_insumo" placeholder="Número INSUMO">
                </div>
                <div class="col-md-2">
                    <label for="filter_nurc" class="form-label">NURC</label>
                    <input type="text" class="form-control" id="filter_nurc" name="filter_nurc" placeholder="Número NURC">
                </div>
                <div class="col-md-2">
                    <label for="filter_estado" class="form-label">Estado</label>
                    <select class="form-select" id="filter_estado" name="filter_estado">
                        <option value="">Todos</option>
                        <option value="Pendiente">Pendiente</option>
                        <option value="En Proceso">En Proceso</option>
                        <option value="Completado">Completado</option>
                        <option value="Archivado">Archivado</option>
                    </select>
                </div>
                <div class="col-md-2">
                    <label for="filter_alerta" class="form-label">Alerta</label>
                    <select class="form-select" id="filter_alerta" name="filter_alerta">
                        <option value="">Todas</option>
                        <option value="ALTA PRIORIDAD">Alta Prioridad</option>
                        <option value="ATENCIÓN">Atención</option>
                        <option value="NORMAL">Normal</option>
                    </select>
                </div>
                <div class="col-md-2">
                    <label for="filter_vigilado" class="form-label">Vigilado</label>
                    <input type="text" class="form-control" id="filter_vigilado" name="filter_vigilado" placeholder="Nombre vigilado">
                </div>
                <div class="col-md-2">
                    <label for="filter_fecha_desde" class="form-label">Fecha Desde</label>
                    <input type="date" class="form-control" id="filter_fecha_desde" name="filter_fecha_desde">
                </div>
                <div class="col-md-2">
                    <label for="filter_fecha_hasta" class="form-label">Fecha Hasta</label>
                    <input type="date" class="form-control" id="filter_fecha_hasta" name="filter_fecha_hasta">
                </div>
                <div class="col-md-4">
                    <label class="form-label">&nbsp;</label>
                    <div>
                        <button type="button" class="btn btn-primary btn-sm" onclick="aplicarFiltros()">
                            <i class="fas fa-search"></i> Aplicar Filtros
                        </button>
                        <button type="button" class="btn btn-secondary btn-sm" onclick="limpiarFiltros()">
                            <i class="fas fa-broom"></i> Limpiar
                        </button>
                    </div>
                </div>
            </form>
        </div>

        <div class="table-responsive">
            <table class="table table-striped table-bordered table-hover table-sm">
                <thead class="table-dark">
                    <tr>
                        <th class="sticky-col">N°</th>
                        <th>MES RECEPCIÓN</th>
                        <th>NURC</th>
                        <th>FECHA NURC</th>
                        <th>DEPENDENCIA</th>
                        <th>VIGILADO</th>
                        <th>NIT/CC</th>
                        <th>ASUNTO</th>
                        <th>MACROMOTIVOS</th>
                        <th>FECHA CADUCIDAD</th>
                        <th>PROCEDE DEV</th>
                        <th>CAUSALES DEV</th>
                        <th>MEMORANDO DEV</th>
                        <th>FECHA MEM. DEV</th>
                        <th>FUNCIONARIO REV</th>
                        <th>FECHA REV SOL</th>
                        <th>NRO-INSUMO</th>
                        <th>SIAD</th>
                        <th>MOTIVO INVEST</th>
                        <th>SUSTANCIADOR</th>
                        <th>FECHA ENT REP</th>
                        <th>REVISOR</th>
                        <th>CARPETAS/FOLIOS</th>
                        <th>ETAPA</th>
                        <th>DESC ETAPA</th>
                        <th>DIRECCIÓN</th>
                        <th>ALERTA</th>
                        <th>OBS GENERALES</th>
                        <th>DÍAS FALTANTES</th>
                        <th>ESTADO</th>
                        <th>OBSERVACIONES</th>
                        <th>ARCHIVO ACTIVO</th>
                        <th>PROCESO</th>
                        <th>MESES</th>
                        <th>CADUCIDAD</th>
                        <th>RECURSO/OTROS</th>
                        <th class="sticky-actions">ACCIONES</th>
                    </tr>
                </thead>
                <tbody id="tablaDatos">
                    {% for registro in registros %}
                    <tr>
                        <td class="sticky-col"><strong>{{ registro.get('N°', '') }}</strong></td>
                        <td class="campo-pequeno">{{ registro.get('MES_RECEPCION_INSUMOS', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('NURC', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('FECHA NURC', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO', '') }}">
                            {{ registro.get('DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO', '') }}
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('VIGILADO', '') }}">
                            {{ registro.get('VIGILADO', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('NIT-CC', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('ASUNTO-OBSERVACIONES', '') }}">
                            {{ registro.get('ASUNTO-OBSERVACIONES', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('MACROMOTIVOS', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('FECHA ESTIMADA CADUCIDAD', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('PROCEDE DEVOLUCION', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('CAUSALES DEVOLUCION', '') }}">
                            {{ registro.get('CAUSALES DEVOLUCION', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('MEMORANDO DEVOLUCION', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('FECHA MEMORANDO DEVOLUCION', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('FUNCIONARIO QUE REVISO SOLICITUD', '') }}">
                            {{ registro.get('FUNCIONARIO QUE REVISO SOLICITUD', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('FECHA REVISION SOLICITUD', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('NRO-INSUMO', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('SIAD', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('MOTIVO DE INVESTIGACIÓN', '') }}">
                            {{ registro.get('MOTIVO DE INVESTIGACIÓN', '') }}
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('SUSTANCIADOR', '') }}">
                            {{ registro.get('SUSTANCIADOR', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('FECHA DE ENTREGA DEL REPARTO', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('REVISOR', '') }}">
                            {{ registro.get('REVISOR', '') }}
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('NÚMERO DE CARPETAS, FOLIOS Y CD', '') }}">
                            {{ registro.get('NÚMERO DE CARPETAS, FOLIOS Y CD', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('ETAPA', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('DESCRIPCION_ETAPA', '') }}">
                            {{ registro.get('DESCRIPCION_ETAPA', '') }}
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('DIRECCIÓN A LA QUE PERTENECE', '') }}">
                            {{ registro.get('DIRECCIÓN A LA QUE PERTENECE', '') }}
                        </td>
                        <td class="campo-pequeno">
                            {% if registro.get('ALERTA CADUCIDAD') == 'ALTA PRIORIDAD' %}
                                <span class="badge badge-alerta-alta">ALTA</span>
                            {% elif registro.get('ALERTA CADUCIDAD') == 'ATENCIÓN' %}
                                <span class="badge badge-alerta-atencion">ATEN.</span>
                            {% else %}
                                <span class="badge badge-alerta-normal">NORM</span>
                            {% endif %}
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('OBSERVACIONES GENERALES', '') }}">
                            {{ registro.get('OBSERVACIONES GENERALES', '') }}
                        </td>
                        <td class="campo-pequeno">
                            {% if registro.get('DÍAS QUE FALTAN POR CADUCAR') %}
                                <span class="badge {% if registro.get('DÍAS QUE FALTAN POR CADUCAR') <= 7 %}bg-danger{% elif registro.get('DÍAS QUE FALTAN POR CADUCAR') <= 30 %}bg-warning{% else %}bg-success{% endif %}">
                                    {{ registro.get('DÍAS QUE FALTAN POR CADUCAR', '') }}
                                </span>
                            {% endif %}
                        </td>
                        <td class="campo-pequeno">
                            <span class="badge {% if registro.get('ESTADO ACTUAL') == 'Completado' %}bg-success{% elif registro.get('ESTADO ACTUAL') == 'En Proceso' %}bg-warning{% else %}bg-secondary{% endif %}">
                                {{ registro.get('ESTADO ACTUAL', '') }}
                            </span>
                        </td>
                        <td class="texto-truncado" title="{{ registro.get('OBSERVACIONES', '') }}">
                            {{ registro.get('OBSERVACIONES', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('ARCHIVO_ACTIVO', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('PROCESO', '') }}">
                            {{ registro.get('PROCESO', '') }}
                        </td>
                        <td class="campo-pequeno">{{ registro.get('MESES', '') }}</td>
                        <td class="campo-pequeno">{{ registro.get('CADUCIDAD', '') }}</td>
                        <td class="texto-truncado" title="{{ registro.get('RECURSO/OTROS', '') }}">
                            {{ registro.get('RECURSO/OTROS', '') }}
                        </td>
                        <td class="sticky-actions">
                            <div class="btn-group-vertical btn-group-sm">
                                <button class="btn btn-warning btn-action" onclick="editarRegistro({{ registro.get('N°', '') }})" title="Editar">
                                    <i class="fas fa-edit"></i>
                                </button>
                                <button class="btn btn-info btn-action" onclick="verDetalles({{ registro.get('N°', '') }})" title="Ver Detalles">
                                    <i class="fas fa-eye"></i>
                                </button>
                                <button class="btn btn-danger btn-action" onclick="eliminarRegistro({{ registro.get('N°', '') }})" title="Eliminar">
                                    <i class="fas fa-trash"></i>
                                </button>
                            </div>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
        </div>
        
        <div class="mt-3">
            <p class="text-muted">
                <i class="fas fa-info-circle"></i> 
                Mostrando <strong>{{ registros|length }}</strong> registros 
                | <small>Use scroll horizontal y vertical para navegar</small>
            </p>
        </div>
    </div>

    <script>
        function aplicarFiltros() {
            const params = new URLSearchParams();
            
            const siad = document.getElementById('filter_siad').value;
            const insumo = document.getElementById('filter_insumo').value;
            const nurc = document.getElementById('filter_nurc').value;
            const estado = document.getElementById('filter_estado').value;
            const alerta = document.getElementById('filter_alerta').value;
            const vigilado = document.getElementById('filter_vigilado').value;
            const fechaDesde = document.getElementById('filter_fecha_desde').value;
            const fechaHasta = document.getElementById('filter_fecha_hasta').value;
            
            if (siad) params.append('siad', siad);
            if (insumo) params.append('insumo', insumo);
            if (nurc) params.append('nurc', nurc);
            if (estado) params.append('estado', estado);
            if (alerta) params.append('alerta', alerta);
            if (vigilado) params.append('vigilado', vigilado);
            if (fechaDesde) params.append('fecha_desde', fechaDesde);
            if (fechaHasta) params.append('fecha_hasta', fechaHasta);
            
            window.location.href = '/ver-datos?' + params.toString();
        }
        
        function limpiarFiltros() {
            document.getElementById('filterForm').reset();
            window.location.href = '/ver-datos';
        }
        
        function editarRegistro(id) {
            if (confirm('¿Estás seguro de que quieres editar este registro?')) {
                window.location.href = '/editar-registro?id=' + id;
            }
        }
        
        function verDetalles(id) {
            window.location.href = '/ver-detalles?id=' + id;
        }
        
        function eliminarRegistro(id) {
            if (confirm('¿Estás seguro de que quieres eliminar este registro? Esta acción no se puede deshacer.')) {
                fetch('/eliminar-registro?id=' + id, { method: 'DELETE' })
                    .then(response => response.json())
                    .then(data => {
                        if (data.success) {
                            alert('✅ ' + data.success);
                            location.reload();
                        } else {
                            alert('❌ Error: ' + data.error);
                        }
                    })
                    .catch(error => {
                        alert('❌ Error de conexión: ' + error);
                    });
            }
        }
        
        // Cargar valores de los filtros desde la URL
        window.addEventListener('load', function() {
            const urlParams = new URLSearchParams(window.location.search);
            document.getElementById('filter_siad').value = urlParams.get('siad') || '';
            document.getElementById('filter_insumo').value = urlParams.get('insumo') || '';
            document.getElementById('filter_nurc').value = urlParams.get('nurc') || '';
            document.getElementById('filter_estado').value = urlParams.get('estado') || '';
            document.getElementById('filter_alerta').value = urlParams.get('alerta') || '';
            document.getElementById('filter_vigilado').value = urlParams.get('vigilado') || '';
            document.getElementById('filter_fecha_desde').value = urlParams.get('fecha_desde') || '';
            document.getElementById('filter_fecha_hasta').value = urlParams.get('fecha_hasta') || '';
        });

        // Tooltips para texto truncado
        document.addEventListener('DOMContentLoaded', function() {
            var tooltipTriggerList = [].slice.call(document.querySelectorAll('[title]'));
            var tooltipList = tooltipTriggerList.map(function(tooltipTriggerEl) {
                return new bootstrap.Tooltip(tooltipTriggerEl);
            });
        });
    </script>
    
    <!-- Bootstrap JS para tooltips -->
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>
'''

PRODUCTIVIDAD_HTML = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Control de Productividad</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        .section-card {
            background: #f8f9fa;
            border-radius: 10px;
            padding: 20px;
            margin-bottom: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .section-title {
            color: #007bff;
            border-bottom: 3px solid #007bff;
            padding-bottom: 10px;
            margin-bottom: 20px;
        }
        .table-responsive {
            max-height: 60vh;
            overflow-y: auto;
        }
        .editable-field {
            border: 1px dashed #007bff;
            padding: 5px;
            cursor: pointer;
            min-width: 120px;
        }
        .editable-field:hover {
            background-color: #e3f2fd;
        }
        .tag-devolucion {
            display: inline-block;
            padding: 4px 8px;
            border-radius: 12px;
            font-size: 0.8rem;
            margin: 2px;
        }
        .tag-delegado { background-color: #ff9800; color: white; }
        .tag-director { background-color: #f44336; color: white; }
        .tag-revisor { background-color: #9c27b0; color: white; }
        .dias-habiles {
            font-weight: bold;
            color: #28a745;
        }
    </style>
</head>
<body>
    <nav class="navbar navbar-dark bg-success">
        <div class="container-fluid">
            <span class="navbar-brand mb-0 h1"><i class="fas fa-users"></i> Control de Productividad</span>
            <div>
                <a href="/" class="btn btn-light btn-sm"><i class="fas fa-edit"></i> Nuevo Registro</a>
                <a href="/dashboard" class="btn btn-light btn-sm"><i class="fas fa-chart-bar"></i> Dashboard</a>
                <a href="/ver-datos" class="btn btn-light btn-sm"><i class="fas fa-table"></i> Ver Datos</a>
            </div>
        </div>
    </nav>

    <div class="container-fluid mt-4">
        
        <!-- SECCIÓN SUSTANCIADORES -->
        <div class="section-card">
            <h3 class="section-title"><i class="fas fa-user-tie"></i> Control de Sustanciadores</h3>
            
            <div class="table-responsive">
                <table class="table table-striped table-hover">
                    <thead class="table-dark">
                        <tr>
                            <th>SIAD</th>
                            <th>Vigilado</th>
                            <th>Etapa Jurídica</th>
                            <th>Sustanciador</th>
                            <th>Fecha Caducidad</th>
                            <th>Fecha Entrega Reparto</th>
                            <th>Fecha Entrega Revisión</th>
                            <th>Días Hábiles</th>
                        </tr>
                    </thead>
                    <tbody>
                        {% for registro in sustanciadores %}
                        <tr>
                            <td>{{ registro.get('SIAD', '') }}</td>
                            <td>{{ registro.get('VIGILADO', '') }}</td>
                            <td>{{ registro.get('ETAPA_JURIDICA', '') }}</td>
                            <td>{{ registro.get('NOMBRE_FUNCIONARIO', '') }}</td>
                            <td>{{ registro.get('FECHA_CADUCIDAD', '') }}</td>
                            <td>{{ registro.get('FECHA_ENTREGA_REPARTO', '') }}</td>
                            <td class="editable-field" data-id="{{ registro.get('ID', '') }}" data-field="FECHA_ENTREGA_REVISION" onclick="editarFecha(this)">
                                {{ registro.get('FECHA_ENTREGA_REVISION', 'Click para editar') }}
                            </td>
                            <td class="dias-habiles">{{ registro.get('DIAS_HABILES_TRABAJADOS', '') }}</td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </div>

        <!-- SECCIÓN REVISORES -->
        <div class="section-card">
            <h3 class="section-title"><i class="fas fa-user-check"></i> Control de Revisores</h3>
            
            <div class="table-responsive">
                <table class="table table-striped table-hover">
                    <thead class="table-dark">
                        <tr>
                            <th>SIAD</th>
                            <th>Vigilado</th>
                            <th>Etapa Jurídica</th>
                            <th>Revisor</th>
                            <th>Fecha Caducidad</th>
                            <th>Fecha Entrega Reparto</th>
                            <th>Fecha Entrega Director</th>
                            <th>Estado Devolución</th>
                            <th>Días Hábiles</th>
                        </tr>
                    </thead>
                    <tbody>
                        {% for registro in revisores %}
                        <tr>
                            <td>{{ registro.get('SIAD', '') }}</td>
                            <td>{{ registro.get('VIGILADO', '') }}</td>
                            <td>{{ registro.get('ETAPA_JURIDICA', '') }}</td>
                            <td>{{ registro.get('NOMBRE_FUNCIONARIO', '') }}</td>
                            <td>{{ registro.get('FECHA_CADUCIDAD', '') }}</td>
                            <td>{{ registro.get('FECHA_ENTREGA_REPARTO', '') }}</td>
                            <td class="editable-field" data-id="{{ registro.get('ID', '') }}" data-field="FECHA_ENTREGA_DIRECTOR" onclick="editarFecha(this)">
                                {{ registro.get('FECHA_ENTREGA_DIRECTOR', 'Click para editar') }}
                            </td>
                            <td class="editable-field" data-id="{{ registro.get('ID', '') }}" data-field="ESTADO_DEVOLUCION" onclick="editarEstado(this)">
                                {% if registro.get('ESTADO_DEVOLUCION') %}
                                    {% if registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el delegado' %}
                                        <span class="tag-devolucion tag-delegado">Delegado</span>
                                    {% elif registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el director' %}
                                        <span class="tag-devolucion tag-director">Director</span>
                                    {% elif registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el revisor' %}
                                        <span class="tag-devolucion tag-revisor">Revisor</span>
                                    {% endif %}
                                {% else %}
                                    Click para editar
                                {% endif %}
                            </td>
                            <td class="dias-habiles">{{ registro.get('DIAS_HABILES_TRABAJADOS', '') }}</td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </div>
    </div>

    <script>
        function editarFecha(elemento) {
            const valorActual = elemento.textContent.trim();
            const fechaActual = valorActual === 'Click para editar' ? '' : valorActual;
            
            const input = document.createElement('input');
            input.type = 'date';
            input.value = fechaActual;
            input.className = 'form-control';
            
            elemento.innerHTML = '';
            elemento.appendChild(input);
            input.focus();
            
            input.addEventListener('blur', function() {
                guardarCampo(elemento, input.value);
            });
            
            input.addEventListener('keypress', function(e) {
                if (e.key === 'Enter') {
                    guardarCampo(elemento, input.value);
                }
            });
        }
        
        function editarEstado(elemento) {
            const valorActual = elemento.textContent.trim();
            
            const select = document.createElement('select');
            select.className = 'form-select';
            
            const opciones = [
                { value: '', text: 'Seleccionar...' },
                { value: 'Devuelto para ajustes por el delegado', text: 'Devuelto por Delegado' },
                { value: 'Devuelto para ajustes por el director', text: 'Devuelto por Director' },
                { value: 'Devuelto para ajustes por el revisor', text: 'Devuelto por Revisor' }
            ];
            
            opciones.forEach(opcion => {
                const option = document.createElement('option');
                option.value = opcion.value;
                option.textContent = opcion.text;
                if (valorActual.includes(opcion.value)) {
                    option.selected = true;
                }
                select.appendChild(option);
            });
            
            elemento.innerHTML = '';
            elemento.appendChild(select);
            select.focus();
            
            select.addEventListener('blur', function() {
                guardarCampo(elemento, select.value);
            });
            
            select.addEventListener('change', function() {
                guardarCampo(elemento, select.value);
            });
        }
        
        function guardarCampo(elemento, valor) {
            const id = elemento.dataset.id;
            const campo = elemento.dataset.field;
            
            fetch('/actualizar-productividad', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({
                    id: id,
                    campo: campo,
                    valor: valor
                })
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    location.reload();
                } else {
                    alert('Error: ' + data.error);
                    elemento.textContent = 'Error al guardar';
                }
            })
            .catch(error => {
                alert('Error de conexión: ' + error);
                elemento.textContent = 'Error al guardar';
            });
        }
    </script>
</body>
</html>
'''

PRODUCTIVIDAD_HTML_COMPLETO = '''
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Control de Productividad</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        .section-card {
            background: #f8f9fa;
            border-radius: 10px;
            padding: 20px;
            margin-bottom: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .section-title {
            color: #007bff;
            border-bottom: 3px solid #007bff;
            padding-bottom: 10px;
            margin-bottom: 20px;
        }
        .table-responsive {
            max-height: 60vh;
            overflow-y: auto;
        }
        .editable-field {
            border: 1px dashed #007bff;
            padding: 8px;
            cursor: pointer;
            min-width: 120px;
            background-color: #f8f9fa;
            border-radius: 4px;
            transition: all 0.3s ease;
        }
        .editable-field:hover {
            background-color: #e3f2fd;
            border-color: #0056b3;
        }
        .tag-devolucion {
            display: inline-block;
            padding: 6px 12px;
            border-radius: 15px;
            font-size: 0.85rem;
            font-weight: 500;
            margin: 2px;
            cursor: pointer;
            transition: all 0.3s ease;
        }
        .tag-delegado { 
            background-color: #ff9800; 
            color: white; 
            border: 2px solid #f57c00;
        }
        .tag-director { 
            background-color: #f44336; 
            color: white; 
            border: 2px solid #d32f2f;
        }
        .tag-revisor { 
            background-color: #9c27b0; 
            color: white; 
            border: 2px solid #7b1fa2;
        }
        .tag-sin-estado {
            background-color: #6c757d;
            color: white;
            border: 2px solid #495057;
        }
        .dias-habiles {
            font-weight: bold;
            color: #28a745;
            font-size: 1.1rem;
        }
        .filter-section {
            background: #e9ecef;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            border-left: 4px solid #007bff;
        }
        .loading {
            opacity: 0.6;
            pointer-events: none;
        }
    </style>
</head>
<body>
    <nav class="navbar navbar-dark bg-success">
        <div class="container-fluid">
            <span class="navbar-brand mb-0 h1"><i class="fas fa-users"></i> Control de Productividad</span>
            <div>
                <a href="/" class="btn btn-light btn-sm"><i class="fas fa-edit"></i> Nuevo Registro</a>
                <a href="/dashboard" class="btn btn-light btn-sm"><i class="fas fa-chart-bar"></i> Dashboard</a>
                <a href="/ver-datos" class="btn btn-light btn-sm"><i class="fas fa-table"></i> Ver Datos</a>
            </div>
        </div>
    </nav>

    <div class="container-fluid mt-4">
        
        <!-- ALERTA DE ESTADO -->
        <div id="alertContainer" class="alert" style="display: none;">
            <i class="fas fa-check-circle"></i> <span id="alertMessage"></span>
        </div>
        
        <!-- SECCIÓN SUSTANCIADORES -->
        <div class="section-card">
            <h3 class="section-title"><i class="fas fa-user-tie"></i> Control de Sustanciadores</h3>
            
            <!-- Filtros para Sustanciadores -->
            <div class="filter-section">
                <h6><i class="fas fa-filter"></i> Filtros de Búsqueda</h6>
                <div class="row">
                    <div class="col-md-3">
                        <input type="text" class="form-control form-control-sm" id="filter_sust_siad" placeholder="Filtrar por SIAD">
                    </div>
                    <div class="col-md-3">
                        <input type="text" class="form-control form-control-sm" id="filter_sust_nombre" placeholder="Filtrar por Sustanciador">
                    </div>
                    <div class="col-md-3">
                        <select class="form-select form-select-sm" id="filter_sust_etapa">
                            <option value="">Todas las Etapas</option>
                            <option value="PRELIMINAR">PRELIMINAR</option>
                            <option value="APERTURA">APERTURA</option>
                            <option value="PRUEBAS Y ALEGATOS">PRUEBAS Y ALEGATOS</option>
                            <option value="DECISION">DECISION</option>
                            <option value="RECURSO DE REPOSICION">RECURSO DE REPOSICION</option>
                            <option value="NULIDAD">NULIDAD</option>
                            <option value="REVOCATORIA">REVOCATORIA</option>
                        </select>
                    </div>
                    <div class="col-md-3">
                        <button class="btn btn-primary btn-sm" onclick="filtrarSustanciadores()">
                            <i class="fas fa-search"></i> Filtrar
                        </button>
                        <button class="btn btn-secondary btn-sm" onclick="limpiarFiltrosSust()">
                            <i class="fas fa-broom"></i> Limpiar
                        </button>
                    </div>
                </div>
            </div>

            <div class="table-responsive">
                <table class="table table-striped table-hover">
                    <thead class="table-dark">
                        <tr>
                            <th>SIAD</th>
                            <th>Vigilado</th>
                            <th>Etapa Jurídica</th>
                            <th>Sustanciador</th>
                            <th>Fecha Caducidad</th>
                            <th>Fecha Entrega Reparto</th>
                            <th>Fecha Entrega Revisión</th>
                            <th>Días Hábiles</th>
                        </tr>
                    </thead>
                    <tbody id="tabla-sustanciadores">
                        {% for registro in sustanciadores %}
                        <tr>
                            <td>{{ registro.get('SIAD', '') }}</td>
                            <td>{{ registro.get('VIGILADO', '') }}</td>
                            <td>{{ registro.get('ETAPA_JURIDICA', '') }}</td>
                            <td>{{ registro.get('NOMBRE_FUNCIONARIO', '') }}</td>
                            <td>{{ registro.get('FECHA_CADUCIDAD', '') }}</td>
                            <td>{{ registro.get('FECHA_ENTREGA_REPARTO', '') }}</td>
                            <td class="editable-field" 
                                data-id="{{ registro.get('ID', '') }}" 
                                data-field="FECHA_ENTREGA_REVISION" 
                                onclick="editarFecha(this)"
                                title="Click para editar fecha">
                                {{ registro.get('FECHA_ENTREGA_REVISION', 'Click para editar') }}
                            </td>
                            <td class="dias-habiles">
                                {% if registro.get('DIAS_HABILES_TRABAJADOS') %}
                                    {{ registro.get('DIAS_HABILES_TRABAJADOS') }} días
                                {% else %}
                                    -
                                {% endif %}
                            </td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </div>

        <!-- SECCIÓN REVISORES -->
        <div class="section-card">
            <h3 class="section-title"><i class="fas fa-user-check"></i> Control de Revisores</h3>
            
            <!-- Filtros para Revisores -->
            <div class="filter-section">
                <h6><i class="fas fa-filter"></i> Filtros de Búsqueda</h6>
                <div class="row">
                    <div class="col-md-2">
                        <input type="text" class="form-control form-control-sm" id="filter_rev_siad" placeholder="Filtrar por SIAD">
                    </div>
                    <div class="col-md-2">
                        <input type="text" class="form-control form-control-sm" id="filter_rev_nombre" placeholder="Filtrar por Revisor">
                    </div>
                    <div class="col-md-2">
                        <select class="form-select form-select-sm" id="filter_rev_etapa">
                            <option value="">Todas las Etapas</option>
                            <option value="PRELIMINAR">PRELIMINAR</option>
                            <option value="APERTURA">APERTURA</option>
                            <option value="PRUEBAS Y ALEGATOS">PRUEBAS Y ALEGATOS</option>
                            <option value="DECISION">DECISION</option>
                            <option value="RECURSO DE REPOSICION">RECURSO DE REPOSICION</option>
                            <option value="NULIDAD">NULIDAD</option>
                            <option value="REVOCATORIA">REVOCATORIA</option>
                        </select>
                    </div>
                    <div class="col-md-3">
                        <select class="form-select form-select-sm" id="filter_rev_devolucion">
                            <option value="">Todos los Estados</option>
                            <option value="Devuelto para ajustes por el delegado">Devuelto por Delegado</option>
                            <option value="Devuelto para ajustes por el director">Devuelto por Director</option>
                            <option value="Devuelto para ajustes por el revisor">Devuelto por Revisor</option>
                        </select>
                    </div>
                    <div class="col-md-3">
                        <button class="btn btn-primary btn-sm" onclick="filtrarRevisores()">
                            <i class="fas fa-search"></i> Filtrar
                        </button>
                        <button class="btn btn-secondary btn-sm" onclick="limpiarFiltrosRev()">
                            <i class="fas fa-broom"></i> Limpiar
                        </button>
                    </div>
                </div>
            </div>

            <div class="table-responsive">
                <table class="table table-striped table-hover">
                    <thead class="table-dark">
                        <tr>
                            <th>SIAD</th>
                            <th>Vigilado</th>
                            <th>Etapa Jurídica</th>
                            <th>Revisor</th>
                            <th>Fecha Caducidad</th>
                            <th>Fecha Entrega Reparto</th>
                            <th>Fecha Entrega Director</th>
                            <th>Estado Devolución</th>
                            <th>Días Hábiles</th>
                        </tr>
                    </thead>
                    <tbody id="tabla-revisores">
                        {% for registro in revisores %}
                        <tr>
                            <td>{{ registro.get('SIAD', '') }}</td>
                            <td>{{ registro.get('VIGILADO', '') }}</td>
                            <td>{{ registro.get('ETAPA_JURIDICA', '') }}</td>
                            <td>{{ registro.get('NOMBRE_FUNCIONARIO', '') }}</td>
                            <td>{{ registro.get('FECHA_CADUCIDAD', '') }}</td>
                            <td>{{ registro.get('FECHA_ENTREGA_REPARTO', '') }}</td>
                            <td class="editable-field" 
                                data-id="{{ registro.get('ID', '') }}" 
                                data-field="FECHA_ENTREGA_DIRECTOR" 
                                onclick="editarFecha(this)"
                                title="Click para editar fecha">
                                {{ registro.get('FECHA_ENTREGA_DIRECTOR', 'Click para editar') }}
                            </td>
                            <td class="editable-field" 
                                data-id="{{ registro.get('ID', '') }}" 
                                data-field="ESTADO_DEVOLUCION" 
                                onclick="editarEstado(this)"
                                title="Click para editar estado">
                                {% if registro.get('ESTADO_DEVOLUCION') %}
                                    {% if registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el delegado' %}
                                        <span class="tag-devolucion tag-delegado">Devuelto por Delegado</span>
                                    {% elif registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el director' %}
                                        <span class="tag-devolucion tag-director">Devuelto por Director</span>
                                    {% elif registro.get('ESTADO_DEVOLUCION') == 'Devuelto para ajustes por el revisor' %}
                                        <span class="tag-devolucion tag-revisor">Devuelto por Revisor</span>
                                    {% endif %}
                                {% else %}
                                    <span class="tag-devolucion tag-sin-estado">Click para editar</span>
                                {% endif %}
                            </td>
                            <td class="dias-habiles">
                                {% if registro.get('DIAS_HABILES_TRABAJADOS') %}
                                    {{ registro.get('DIAS_HABILES_TRABAJADOS') }} días
                                {% else %}
                                    -
                                {% endif %}
                            </td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>
        </div>
    </div>

    <script>
        function editarFecha(elemento) {
            const valorActual = elemento.textContent.trim();
            const fechaActual = valorActual === 'Click para editar' ? '' : valorActual;
            
            const input = document.createElement('input');
            input.type = 'date';
            input.value = fechaActual;
            input.className = 'form-control form-control-sm';
            input.style.minWidth = '150px';
            
            elemento.innerHTML = '';
            elemento.appendChild(input);
            elemento.classList.add('loading');
            input.focus();
            
            input.addEventListener('blur', function() {
                guardarCampo(elemento, input.value);
            });
            
            input.addEventListener('keypress', function(e) {
                if (e.key === 'Enter') {
                    guardarCampo(elemento, input.value);
                }
            });
        }
        
        function editarEstado(elemento) {
            const valorActual = elemento.querySelector('.tag-devolucion') ? 
                elemento.querySelector('.tag-devolucion').textContent.trim() : '';
            
            const select = document.createElement('select');
            select.className = 'form-select form-select-sm';
            select.style.minWidth = '200px';
            
            const opciones = [
                { value: '', text: 'Seleccionar estado...' },
                { value: 'Devuelto para ajustes por el delegado', text: 'Devuelto por Delegado' },
                { value: 'Devuelto para ajustes por el director', text: 'Devuelto por Director' },
                { value: 'Devuelto para ajustes por el revisor', text: 'Devuelto por Revisor' }
            ];
            
            opciones.forEach(opcion => {
                const option = document.createElement('option');
                option.value = opcion.value;
                option.textContent = opcion.text;
                if (valorActual.includes(opcion.text)) {
                    option.selected = true;
                }
                select.appendChild(option);
            });
            
            elemento.innerHTML = '';
            elemento.appendChild(select);
            elemento.classList.add('loading');
            select.focus();
            
            select.addEventListener('blur', function() {
                guardarCampo(elemento, select.value);
            });
            
            select.addEventListener('change', function() {
                guardarCampo(elemento, select.value);
            });
        }
        
        function guardarCampo(elemento, valor) {
            const id = elemento.dataset.id;
            const campo = elemento.dataset.field;
            
            elemento.classList.add('loading');
            
            fetch('/actualizar-productividad', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                },
                body: JSON.stringify({
                    id: id,
                    campo: campo,
                    valor: valor
                })
            })
            .then(response => response.json())
            .then(data => {
                elemento.classList.remove('loading');
                if (data.success) {
                    mostrarAlerta('✅ ' + data.success, 'success');
                    setTimeout(() => {
                        location.reload();
                    }, 1000);
                } else {
                    mostrarAlerta('❌ Error: ' + data.error, 'danger');
                    elemento.textContent = 'Error al guardar';
                }
            })
            .catch(error => {
                elemento.classList.remove('loading');
                mostrarAlerta('❌ Error de conexión: ' + error, 'danger');
                elemento.textContent = 'Error al guardar';
            });
        }
        
        function mostrarAlerta(mensaje, tipo) {
            const alertContainer = document.getElementById('alertContainer');
            const alertMessage = document.getElementById('alertMessage');
            
            alertMessage.textContent = mensaje;
            alertContainer.className = `alert alert-${tipo}`;
            alertContainer.style.display = 'block';
            
            setTimeout(() => {
                alertContainer.style.display = 'none';
            }, 3000);
        }
        
        function filtrarSustanciadores() {
            const siad = document.getElementById('filter_sust_siad').value.toLowerCase();
            const nombre = document.getElementById('filter_sust_nombre').value.toLowerCase();
            const etapa = document.getElementById('filter_sust_etapa').value.toLowerCase();
            
            const tabla = document.getElementById('tabla-sustanciadores');
            const filas = tabla.getElementsByTagName('tr');
            
            for (let i = 0; i < filas.length; i++) {
                const fila = filas[i];
                const celdas = fila.getElementsByTagName('td');
                
                if (celdas.length > 0) {
                    const siladTexto = celdas[0].textContent.toLowerCase();
                    const etapaTexto = celdas[2].textContent.toLowerCase();
                    const nombreTexto = celdas[3].textContent.toLowerCase();
                    
                    const mostrar = (siad === '' || siladTexto.includes(siad)) &&
                                   (nombre === '' || nombreTexto.includes(nombre)) &&
                                   (etapa === '' || etapaTexto.includes(etapa));
                    
                    fila.style.display = mostrar ? '' : 'none';
                }
            }
        }
        
        function limpiarFiltrosSust() {
            document.getElementById('filter_sust_siad').value = '';
            document.getElementById('filter_sust_nombre').value = '';
            document.getElementById('filter_sust_etapa').value = '';
            filtrarSustanciadores();
        }
        
        function filtrarRevisores() {
            const siad = document.getElementById('filter_rev_siad').value.toLowerCase();
            const nombre = document.getElementById('filter_rev_nombre').value.toLowerCase();
            const etapa = document.getElementById('filter_rev_etapa').value.toLowerCase();
            const devolucion = document.getElementById('filter_rev_devolucion').value.toLowerCase();
            
            const tabla = document.getElementById('tabla-revisores');
            const filas = tabla.getElementsByTagName('tr');
            
            for (let i = 0; i < filas.length; i++) {
                const fila = filas[i];
                const celdas = fila.getElementsByTagName('td');
                
                if (celdas.length > 0) {
                    const siladTexto = celdas[0].textContent.toLowerCase();
                    const etapaTexto = celdas[2].textContent.toLowerCase();
                    const nombreTexto = celdas[3].textContent.toLowerCase();
                    const devolucionTexto = celdas[7].textContent.toLowerCase();
                    
                    const mostrar = (siad === '' || siladTexto.includes(siad)) &&
                                   (nombre === '' || nombreTexto.includes(nombre)) &&
                                   (etapa === '' || etapaTexto.includes(etapa)) &&
                                   (devolucion === '' || devolucionTexto.includes(devolucion));
                    
                    fila.style.display = mostrar ? '' : 'none';
                }
            }
        }
        
        function limpiarFiltrosRev() {
            document.getElementById('filter_rev_siad').value = '';
            document.getElementById('filter_rev_nombre').value = '';
            document.getElementById('filter_rev_etapa').value = '';
            document.getElementById('filter_rev_devolucion').value = '';
            filtrarRevisores();
        }
    </script>
</body>
</html>
'''

def init_excel():
    """Inicializa el archivo Excel si no existe"""
    if not os.path.exists(EXCEL_FILE):
        columnas = [
            'N°', 'MES_RECEPCION_INSUMOS', 'NURC', 'FECHA NURC', 
            'DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO', 'VIGILADO', 
            'NIT-CC', 'ASUNTO-OBSERVACIONES', 'MACROMOTIVOS', 
            'FECHA ESTIMADA CADUCIDAD', 'PROCEDE DEVOLUCION', 
            'CAUSALES DEVOLUCION', 'MEMORANDO DEVOLUCION', 
            'FECHA MEMORANDO DEVOLUCION', 'FUNCIONARIO QUE REVISO SOLICITUD', 
            'FECHA REVISION SOLICITUD', 'NRO-INSUMO', 'SIAD', 
            'MOTIVO DE INVESTIGACIÓN', 'SUSTANCIADOR', 
            'FECHA DE ENTREGA DEL REPARTO', 'REVISOR', 
            'NÚMERO DE CARPETAS, FOLIOS Y CD', 'ETAPA', 
            'ETAPA_JURIDICA', 'DESCRIPCION_ETAPA', 'DIRECCIÓN A LA QUE PERTENECE', 
            'ALERTA CADUCIDAD', 'OBSERVACIONES GENERALES', 
            'DÍAS QUE FALTAN POR CADUCAR', 'ESTADO ACTUAL', 
            'OBSERVACIONES', 'ARCHIVO_ACTIVO', 'PROCESO', 
            'MESES', 'CADUCIDAD', 'RECURSO/OTROS',
            'timestamp_creacion'
        ]
        
        df = pd.DataFrame(columns=columnas)
        df.to_excel(EXCEL_FILE, index=False)
        print("✅ Archivo Excel creado con todas las columnas")

def init_productividad_excel():
    """Inicializa el archivo Excel de productividad si no existe"""
    if not os.path.exists(PRODUCTIVIDAD_FILE):
        columnas = [
            'ID', 'SIAD', 'VIGILADO', 'ETAPA_JURIDICA', 'TIPO_FUNCIONARIO',
            'NOMBRE_FUNCIONARIO', 'FECHA_CADUCIDAD', 'FECHA_ENTREGA_REPARTO',
            'FECHA_ENTREGA_REVISION', 'FECHA_ENTREGA_DIRECTOR', 'ESTADO_DEVOLUCION',
            'DIAS_HABILES_TRABAJADOS', 'TIMESTAMP_CREACION', 'TIMESTAMP_ACTUALIZACION'
        ]
        
        df = pd.DataFrame(columns=columnas)
        df.to_excel(PRODUCTIVIDAD_FILE, index=False)
        print("✅ Archivo Excel de productividad creado")

def calcular_dias_faltantes(fecha_caducidad):
    """Calcula días faltantes para caducidad"""
    if pd.isna(fecha_caducidad) or fecha_caducidad == '':
        return ''
    try:
        fecha_cad = pd.to_datetime(fecha_caducidad)
        hoy = datetime.now()
        dias = (fecha_cad - hoy).days
        return max(0, dias)  # No mostrar números negativos
    except:
        return ''

def calcular_alerta_caducidad(dias_faltantes):
    """Calcula alerta de caducidad basada en días faltantes"""
    if dias_faltantes == '':
        return ''
    try:
        dias = int(dias_faltantes)
        if dias <= 60:  # 2 meses
            return 'ALTA PRIORIDAD'
        elif dias <= 180:  # 6 meses
            return 'ATENCIÓN'
        else:
            return 'SIN PRIORIDAD'
    except:
        return ''

def calcular_dias_habiles(fecha_inicio, fecha_fin):
    """Calcula días hábiles entre dos fechas (excluyendo sábados y domingos)"""
    if pd.isna(fecha_inicio) or pd.isna(fecha_fin) or fecha_inicio == '' or fecha_fin == '':
        return ''
    
    try:
        inicio = pd.to_datetime(fecha_inicio)
        fin = pd.to_datetime(fecha_fin)
        
        if fin < inicio:
            return 0
        
        # Calcular días hábiles
        dias_habiles = 0
        fecha_actual = inicio
        
        while fecha_actual <= fin:
            # 0=Lunes, 6=Domingo
            if fecha_actual.weekday() < 5:  # Lunes a Viernes
                dias_habiles += 1
            fecha_actual += timedelta(days=1)
        
        return dias_habiles
    except:
        return ''

def crear_registro_productividad(siad, vigilado, etapa_juridica, sustanciador, revisor, fecha_caducidad, fecha_entrega_reparto):
    """Crea registros de productividad automáticamente"""
    try:
        df_prod = pd.read_excel(PRODUCTIVIDAD_FILE)
        nuevos_registros = []
        
        # Crear registro para sustanciador si existe
        if sustanciador and sustanciador.strip():
            nuevo_id = len(df_prod) + len(nuevos_registros) + 1
            registro_sust = {
                'ID': nuevo_id,
                'SIAD': siad,
                'VIGILADO': vigilado,
                'ETAPA_JURIDICA': etapa_juridica,
                'TIPO_FUNCIONARIO': 'SUSTANCIADOR',
                'NOMBRE_FUNCIONARIO': sustanciador,
                'FECHA_CADUCIDAD': fecha_caducidad,
                'FECHA_ENTREGA_REPARTO': fecha_entrega_reparto,
                'FECHA_ENTREGA_REVISION': '',
                'FECHA_ENTREGA_DIRECTOR': '',
                'ESTADO_DEVOLUCION': '',
                'DIAS_HABILES_TRABAJADOS': '',
                'TIMESTAMP_CREACION': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'TIMESTAMP_ACTUALIZACION': ''
            }
            nuevos_registros.append(registro_sust)
        
        # Crear registro para revisor si existe
        if revisor and revisor.strip():
            nuevo_id = len(df_prod) + len(nuevos_registros) + 1
            registro_rev = {
                'ID': nuevo_id,
                'SIAD': siad,
                'VIGILADO': vigilado,
                'ETAPA_JURIDICA': etapa_juridica,
                'TIPO_FUNCIONARIO': 'REVISOR',
                'NOMBRE_FUNCIONARIO': revisor,
                'FECHA_CADUCIDAD': fecha_caducidad,
                'FECHA_ENTREGA_REPARTO': fecha_entrega_reparto,
                'FECHA_ENTREGA_REVISION': '',
                'FECHA_ENTREGA_DIRECTOR': '',
                'ESTADO_DEVOLUCION': '',
                'DIAS_HABILES_TRABAJADOS': '',
                'TIMESTAMP_CREACION': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'TIMESTAMP_ACTUALIZACION': ''
            }
            nuevos_registros.append(registro_rev)
        
        # Agregar nuevos registros
        if nuevos_registros:
            df_nuevos = pd.DataFrame(nuevos_registros)
            df_prod = pd.concat([df_prod, df_nuevos], ignore_index=True)
            df_prod.to_excel(PRODUCTIVIDAD_FILE, index=False)
            
        return True
    except Exception as e:
        print(f"Error creando registros de productividad: {e}")
        return False

def agregar_datos(datos):
    """Agrega nuevos datos al Excel con cálculos automáticos"""
    try:
        # Leer archivo existente
        df = pd.read_excel(EXCEL_FILE)
        
        # Calcular número consecutivo
        nuevo_numero = len(df) + 1
        
        # Calcular campos automáticos
        dias_faltantes = calcular_dias_faltantes(datos.get('fecha_estimada_caducidad'))
        alerta_caducidad = calcular_alerta_caducidad(dias_faltantes)
        
        # Crear nueva fila
        nueva_fila = {
            'N°': nuevo_numero,
            'MES_RECEPCION_INSUMOS': datos.get('mes_recepcion'),
            'NURC': datos.get('nurc'),
            'FECHA NURC': datos.get('fecha_nurc'),
            'DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO': datos.get('dependencia'),
            'VIGILADO': datos.get('vigilado'),
            'NIT-CC': datos.get('nit_cc'),
            'ASUNTO-OBSERVACIONES': datos.get('asunto'),
            'MACROMOTIVOS': datos.get('macromotivos'),
            'FECHA ESTIMADA CADUCIDAD': datos.get('fecha_estimada_caducidad'),
            'PROCEDE DEVOLUCION': datos.get('procede_devolucion', ''),
            'CAUSALES DEVOLUCION': datos.get('causales_devolucion', ''),
            'MEMORANDO DEVOLUCION': datos.get('memorando_devolucion', ''),
            'FECHA MEMORANDO DEVOLUCION': datos.get('fecha_memorando_devolucion', ''),
            'FUNCIONARIO QUE REVISO SOLICITUD': datos.get('funcionario_revision', ''),
            'FECHA REVISION SOLICITUD': datos.get('fecha_revision_solicitud', ''),
            'NRO-INSUMO': datos.get('nro_insumo', ''),
            'SIAD': datos.get('siad', ''),
            'MOTIVO DE INVESTIGACIÓN': datos.get('motivo_investigacion', ''),
            'SUSTANCIADOR': datos.get('sustanciador', ''),
            'FECHA DE ENTREGA DEL REPARTO': datos.get('fecha_entrega_reparto', ''),
            'REVISOR': datos.get('revisor', ''),
            'NÚMERO DE CARPETAS, FOLIOS Y CD': datos.get('numero_carpetas', ''),
            'ETAPA': datos.get('etapa', ''),
            'ETAPA_JURIDICA': datos.get('etapa_juridica', ''),
            'DESCRIPCION_ETAPA': datos.get('descripcion_etapa', ''),
            'DIRECCIÓN A LA QUE PERTENECE': datos.get('direccion_pertenece', ''),
            'ALERTA CADUCIDAD': alerta_caducidad,
            'OBSERVACIONES GENERALES': datos.get('observaciones_generales', ''),
            'DÍAS QUE FALTAN POR CADUCAR': dias_faltantes,
            'ESTADO ACTUAL': datos.get('estado_actual', ''),
            'OBSERVACIONES': datos.get('observaciones', ''),
            'ARCHIVO_ACTIVO': datos.get('archivo_activo', ''),
            'PROCESO': datos.get('proceso', ''),
            'MESES': datos.get('meses', ''),
            'CADUCIDAD': datos.get('caducidad', ''),
            'RECURSO/OTROS': datos.get('recurso_otros', ''),
            'timestamp_creacion': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
        # Agregar nueva fila
        df = pd.concat([df, pd.DataFrame([nueva_fila])], ignore_index=True)
        
        # Guardar
        df.to_excel(EXCEL_FILE, index=False)
        
        # Crear registros de productividad automáticamente
        crear_registro_productividad(
            siad=datos.get('siad', ''),
            vigilado=datos.get('vigilado', ''),
            etapa_juridica=datos.get('etapa_juridica', ''),
            sustanciador=datos.get('sustanciador', ''),
            revisor=datos.get('revisor', ''),
            fecha_caducidad=datos.get('fecha_estimada_caducidad', ''),
            fecha_entrega_reparto=datos.get('fecha_entrega_reparto', '')
        )
        
        return True
        
    except Exception as e:
        print(f"❌ Error al guardar: {e}")
        return False

def aplicar_filtros(df, request_args):
    """Aplica filtros al DataFrame según los parámetros de la URL"""
    filtered_df = df.copy()
    
    # Filtro por SIAD
    siad_filter = request_args.get('siad')
    if siad_filter:
        filtered_df = filtered_df[filtered_df['SIAD'].astype(str).str.contains(siad_filter, case=False, na=False)]
    
    # Filtro por INSUMO
    insumo_filter = request_args.get('insumo')
    if insumo_filter:
        filtered_df = filtered_df[filtered_df['NRO-INSUMO'].astype(str).str.contains(insumo_filter, case=False, na=False)]
    
    # Filtro por NURC
    nurc_filter = request_args.get('nurc')
    if nurc_filter:
        filtered_df = filtered_df[filtered_df['NURC'].astype(str).str.contains(nurc_filter, case=False, na=False)]
    
    # Filtro por Estado
    estado_filter = request_args.get('estado')
    if estado_filter:
        filtered_df = filtered_df[filtered_df['ESTADO ACTUAL'] == estado_filter]
    
    # Filtro por Alerta
    alerta_filter = request_args.get('alerta')
    if alerta_filter:
        filtered_df = filtered_df[filtered_df['ALERTA CADUCIDAD'] == alerta_filter]
    
    # Filtro por Vigilado
    vigilado_filter = request_args.get('vigilado')
    if vigilado_filter:
        filtered_df = filtered_df[filtered_df['VIGILADO'].astype(str).str.contains(vigilado_filter, case=False, na=False)]
    
    # Filtro por Fecha
    fecha_desde = request_args.get('fecha_desde')
    fecha_hasta = request_args.get('fecha_hasta')
    
    if fecha_desde:
        try:
            fecha_desde_dt = pd.to_datetime(fecha_desde)
            filtered_df = filtered_df[pd.to_datetime(filtered_df['FECHA NURC'], errors='coerce') >= fecha_desde_dt]
        except:
            pass
    
    if fecha_hasta:
        try:
            fecha_hasta_dt = pd.to_datetime(fecha_hasta)
            filtered_df = filtered_df[pd.to_datetime(filtered_df['FECHA NURC'], errors='coerce') <= fecha_hasta_dt]
        except:
            pass
    
    return filtered_df

@app.route('/')
def index():
    return render_template_string(FORMULARIO_HTML)

@app.route('/submit', methods=['POST'])
def submit_form():
    try:
        # Obtener todos los datos del formulario
        datos = {key: request.form.get(key) for key in request.form.keys()}
        
        # Validar campos obligatorios de la Sección 1
        campos_obligatorios = [
            'mes_recepcion', 'nurc', 'fecha_nurc', 'dependencia', 
            'vigilado', 'nit_cc', 'macromotivos', 'fecha_estimada_caducidad',
            'procede_devolucion', 'funcionario_revision', 'fecha_revision_solicitud'
        ]
        
        for campo in campos_obligatorios:
            if not datos.get(campo):
                return jsonify({'error': f'El campo {campo} es obligatorio'}), 400
        
        # Validación condicional para devolución
        if datos.get('procede_devolucion') == 'SI':
            campos_devolucion = ['causales_devolucion', 'memorando_devolucion', 'fecha_memorando_devolucion']
            for campo in campos_devolucion:
                if not datos.get(campo):
                    return jsonify({'error': f'Cuando Procede Devolución es SI, el campo {campo} es obligatorio'}), 400
        
        # Agregar datos al Excel
        if agregar_datos(datos):
            return jsonify({'success': '✅ Registro guardado correctamente'})
        else:
            return jsonify({'error': '❌ Error al guardar el registro'}), 500
            
    except Exception as e:
        return jsonify({'error': f'❌ Error: {str(e)}'}), 500
    
@app.route('/dashboard')
def dashboard():
    """Dashboard para ver resumen de datos"""
    try:
        df = pd.read_excel(EXCEL_FILE)
        
        # Estadísticas (con validación para archivos vacíos)
        total_registros = len(df)
        
        if total_registros == 0:
            # Si no hay datos, mostrar valores en cero
            alertas_alta = 0
            alertas_atencion = 0
            sin_prioridad = 0
            completados = 0
            ultimos_registros = []
        else:
            alertas_alta = len(df[df['ALERTA CADUCIDAD'] == 'ALTA PRIORIDAD'])
            alertas_atencion = len(df[df['ALERTA CADUCIDAD'] == 'ATENCIÓN'])
            sin_prioridad = len(df[df['ALERTA CADUCIDAD'] == 'SIN PRIORIDAD'])
            completados = len(df[df['ESTADO ACTUAL'] == 'Completado'])
            # Últimos 5 registros
            ultimos_registros = df.tail(5).to_dict('records')
        
        return render_template_string(DASHBOARD_HTML, 
                             total_registros=total_registros,
                             alertas_alta=alertas_alta,
                             alertas_atencion=alertas_atencion,
                             sin_prioridad=sin_prioridad,
                             completados=completados,
                             ultimos_registros=ultimos_registros)
    except Exception as e:
        return f"❌ Error al cargar dashboard: {e}"

@app.route('/ver-datos')
def ver_datos():
    """Página para ver todos los datos con filtros"""
    try:
        df = pd.read_excel(EXCEL_FILE)
        
        # Aplicar filtros si existen
        filtered_df = aplicar_filtros(df, request.args)
        
        # Convertir a diccionario para la plantilla
        registros = filtered_df.to_dict('records')
        
        return render_template_string(VER_DATOS_HTML, registros=registros)
    except Exception as e:
        return f"❌ Error al leer datos: {e}"

@app.route('/descargar-excel')
def descargar_excel():
    """Descargar el archivo Excel completo"""
    try:
        if os.path.exists(EXCEL_FILE):
            return send_file(
                EXCEL_FILE,
                as_attachment=True,
                download_name=f'control_insumos_{datetime.now().strftime("%Y-%m-%d")}.xlsx',
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
        else:
            return '''
            <script>
                alert("❌ Archivo Excel no encontrado");
                window.history.back();
            </script>
            '''
    except Exception as e:
        return f'''
        <script>
            alert("❌ Error al descargar: {str(e)}");
            window.history.back();
        </script>
        '''

@app.route('/exportar-excel')
def exportar_excel():
    """Exportar datos filtrados a Excel"""
    try:
        df = pd.read_excel(EXCEL_FILE)
        
        # Aplicar los mismos filtros que en ver-datos
        filtered_df = aplicar_filtros(df, request.args)
        
        # Crear archivo Excel en memoria
        output = io.BytesIO()
        
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            filtered_df.to_excel(writer, sheet_name='Control_Insumos', index=False)
            
            # Autoajustar columnas
            worksheet = writer.sheets['Control_Insumos']
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        output.seek(0)
        
        # Generar nombre del archivo con fecha y hora
        fecha_descarga = datetime.now().strftime("%Y-%m-%d_%H-%M")
        return send_file(
            output,
            as_attachment=True,
            download_name=f'control_insumos_filtrado_{fecha_descarga}.xlsx',
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return f'''
        <script>
            alert("❌ Error al exportar: {str(e)}");
            window.history.back();
        </script>
        '''    
@app.route('/editar-registro')
def editar_registro():
    """Página para editar un registro existente - Formulario completo"""
    try:
        registro_id = int(request.args.get('id'))
        df = pd.read_excel(EXCEL_FILE)
        
        # Buscar el registro por ID
        registro = df[df['N°'] == registro_id]
        
        if registro.empty:
            return "❌ Registro no encontrado", 404
        
        # Convertir a diccionario
        registro_dict = registro.iloc[0].to_dict()
        
        # HTML COMPLETO para editar registro (idéntico al formulario de entrada)
        EDITAR_HTML = '''
        <!DOCTYPE html>
        <html lang="es">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Editar Registro - Sistema de Control de Insumos</title>
            <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
            <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
            <style>
                .container { max-width: 1400px; }
                .form-section { 
                    background: #f8f9fa; 
                    padding: 25px; 
                    margin-bottom: 25px;
                    border-radius: 10px;
                    border-left: 6px solid #28a745;
                    box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                }
                .section-title {
                    color: #28a745;
                    border-bottom: 3px solid #28a745;
                    padding-bottom: 15px;
                    margin-bottom: 25px;
                    font-size: 1.4rem;
                    font-weight: bold;
                }
                .required::after {
                    content: " *";
                    color: red;
                    font-weight: bold;
                }
                .alert-custom {
                    display: none;
                }
                .nav-brand { font-weight: bold; }
                .form-compact .row {
                    margin-bottom: 15px;
                }
                .form-compact label {
                    font-size: 0.95rem;
                    margin-bottom: 5px;
                    font-weight: 500;
                }
                .form-compact .form-control, .form-compact .form-select {
                    font-size: 0.95rem;
                    padding: 8px 12px;
                }
                .conditional-fields {
                    background: #e9ecef;
                    padding: 15px;
                    border-radius: 5px;
                    border-left: 4px solid #ffc107;
                    margin-top: 10px;
                }
                .btn-submit {
                    font-size: 1.1rem;
                    padding: 12px 30px;
                }
                .header-edicion {
                    background: linear-gradient(135deg, #28a745, #20c997);
                }
            </style>
        </head>
        <body>
            <nav class="navbar navbar-dark header-edicion">
                <div class="container">
                    <span class="navbar-brand mb-0 h1"><i class="fas fa-edit"></i> Editando Registro #{{ registro_id }}</span>
                    <div>
                        <a href="/ver-datos" class="btn btn-light btn-sm"><i class="fas fa-arrow-left"></i> Volver a Datos</a>
                        <a href="/" class="btn btn-light btn-sm"><i class="fas fa-plus"></i> Nuevo Registro</a>
                    </div>
                </div>
            </nav>

            <div class="container mt-4">
                <div class="row">
                    <div class="col-12">
                        <div class="alert alert-warning">
                            <i class="fas fa-exclamation-triangle"></i> <strong>Modo Edición:</strong> Estás editando el registro de <strong>{{ registro.get("VIGILADO", "") }}</strong> - NURC: <strong>{{ registro.get("NURC", "") }}</strong>
                        </div>

                        <div class="alert alert-custom" id="alertContainer"></div>

                        <form id="dataForm" class="needs-validation" novalidate>
                            <input type="hidden" name="registro_id" value="{{ registro_id }}">
                            
                            <!-- SECCIÓN 1: DETALLES DE LA SOLICITUD DE INVESTIGACIÓN -->
                            <div class="form-section">
                                <h3 class="section-title"><i class="fas fa-file-alt"></i> Detalles de la Solicitud de Investigación</h3>
                                
                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="mes_recepcion" class="form-label required">MES RECEPCIÓN INSUMOS</label>
                                        <input type="month" class="form-control" id="mes_recepcion" name="mes_recepcion" 
                                               value="{{ registro.get('MES_RECEPCION_INSUMOS', '') }}" required>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="nurc" class="form-label required">NURC</label>
                                        <input type="text" class="form-control" id="nurc" name="nurc" 
                                               value="{{ registro.get('NURC', '') }}" required>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="fecha_nurc" class="form-label required">FECHA NURC</label>
                                        <input type="date" class="form-control" id="fecha_nurc" name="fecha_nurc" 
                                               value="{{ registro.get('FECHA NURC', '') }}" required>
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-6">
                                        <label for="dependencia" class="form-label required">DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO</label>
                                        <input type="text" class="form-control" id="dependencia" name="dependencia" 
                                               value="{{ registro.get('DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO', '') }}" required>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="vigilado" class="form-label required">VIGILADO</label>
                                        <input type="text" class="form-control" id="vigilado" name="vigilado" 
                                               value="{{ registro.get('VIGILADO', '') }}" required>
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-6">
                                        <label for="nit_cc" class="form-label required">NIT/CÉDULA</label>
                                        <input type="text" class="form-control" id="nit_cc" name="nit_cc" 
                                               value="{{ registro.get('NIT-CC', '') }}" required>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="asunto" class="form-label">ASUNTO/OBSERVACIONES</label>
                                        <textarea class="form-control" id="asunto" name="asunto" rows="2">{{ registro.get('ASUNTO-OBSERVACIONES', '') }}</textarea>
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="macromotivos" class="form-label required">MACROMOTIVOS</label>
                                        <select class="form-select" id="macromotivos" name="macromotivos" required>
                                            <option value="">Seleccionar...</option>
                                            <option value="Investigación" {{ "selected" if registro.get('MACROMOTIVOS') == 'Investigación' }}>Investigación</option>
                                            <option value="Fiscalización" {{ "selected" if registro.get('MACROMOTIVOS') == 'Fiscalización' }}>Fiscalización</option>
                                            <option value="Queja" {{ "selected" if registro.get('MACROMOTIVOS') == 'Queja' }}>Queja</option>
                                            <option value="Otro" {{ "selected" if registro.get('MACROMOTIVOS') == 'Otro' }}>Otro</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="fecha_estimada_caducidad" class="form-label required">FECHA ESTIMADA CADUCIDAD</label>
                                        <input type="date" class="form-control" id="fecha_estimada_caducidad" name="fecha_estimada_caducidad" 
                                               value="{{ registro.get('FECHA ESTIMADA CADUCIDAD', '') }}" required>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="procede_devolucion" class="form-label required">PROCEDE DEVOLUCIÓN</label>
                                        <select class="form-select" id="procede_devolucion" name="procede_devolucion" required onchange="toggleDevolucionFields()">
                                            <option value="">Seleccionar...</option>
                                            <option value="SI" {{ "selected" if registro.get('PROCEDE DEVOLUCION') == 'SI' }}>SI</option>
                                            <option value="NO" {{ "selected" if registro.get('PROCEDE DEVOLUCION') == 'NO' }}>NO</option>
                                        </select>
                                    </div>
                                </div>

                                <!-- CAMPOS CONDICIONALES PARA DEVOLUCIÓN -->
                                <div class="conditional-fields" id="devolucionFields" style="display: {{ 'block' if registro.get('PROCEDE DEVOLUCION') == 'SI' else 'none' }};">
                                    <h6 class="text-warning"><i class="fas fa-exclamation-circle"></i> Campos de Devolución</h6>
                                    <div class="row form-compact">
                                        <div class="col-md-4">
                                            <label for="causales_devolucion" class="form-label">CAUSALES DEVOLUCIÓN</label>
                                            <input type="text" class="form-control" id="causales_devolucion" name="causales_devolucion" 
                                                   value="{{ registro.get('CAUSALES DEVOLUCION', '') }}" {{ "required" if registro.get('PROCEDE DEVOLUCION') == 'SI' }}>
                                        </div>
                                        <div class="col-md-4">
                                            <label for="memorando_devolucion" class="form-label">MEMORANDO DEVOLUCIÓN</label>
                                            <input type="text" class="form-control" id="memorando_devolucion" name="memorando_devolucion" 
                                                   value="{{ registro.get('MEMORANDO DEVOLUCION', '') }}" {{ "required" if registro.get('PROCEDE DEVOLUCION') == 'SI' }}>
                                        </div>
                                        <div class="col-md-4">
                                            <label for="fecha_memorando_devolucion" class="form-label">FECHA MEMORANDO DEVOLUCION</label>
                                            <input type="date" class="form-control" id="fecha_memorando_devolucion" name="fecha_memorando_devolucion" 
                                                   value="{{ registro.get('FECHA MEMORANDO DEVOLUCION', '') }}" {{ "required" if registro.get('PROCEDE DEVOLUCION') == 'SI' }}>
                                        </div>
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-6">
                                        <label for="funcionario_revision" class="form-label required">FUNCIONARIO QUE REVISÓ SOLICITUD</label>
                                        <input type="text" class="form-control" id="funcionario_revision" name="funcionario_revision" 
                                               value="{{ registro.get('FUNCIONARIO QUE REVISO SOLICITUD', '') }}" required>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="fecha_revision_solicitud" class="form-label required">FECHA REVISIÓN SOLICITUD</label>
                                        <input type="date" class="form-control" id="fecha_revision_solicitud" name="fecha_revision_solicitud" 
                                               value="{{ registro.get('FECHA REVISION SOLICITUD', '') }}" required>
                                    </div>
                                </div>
                            </div>

                            <!-- SECCIÓN 2: DETALLES DEL REPARTO Y ESTADOS OPERATIVOS -->
                            <div class="form-section">
                                <h3 class="section-title"><i class="fas fa-tasks"></i> Detalles del Reparto y Estados Operativos</h3>
                                
                                <div class="row form-compact">
                                    <div class="col-md-3">
                                        <label for="nro_insumo" class="form-label">NRO-INSUMO</label>
                                        <input type="text" class="form-control" id="nro_insumo" name="nro_insumo" 
                                               value="{{ registro.get('NRO-INSUMO', '') }}">
                                    </div>
                                    <div class="col-md-3">
                                        <label for="siad" class="form-label">SIAD</label>
                                        <input type="text" class="form-control" id="siad" name="siad" 
                                               value="{{ registro.get('SIAD', '') }}">
                                    </div>
                                    <div class="col-md-3">
                                        <label for="motivo_investigacion" class="form-label">MOTIVO DE INVESTIGACIÓN</label>
                                        <input type="text" class="form-control" id="motivo_investigacion" name="motivo_investigacion" 
                                               value="{{ registro.get('MOTIVO DE INVESTIGACIÓN', '') }}">
                                    </div>
                                    <div class="col-md-3">
                                        <label for="sustanciador" class="form-label">SUSTANCIADOR</label>
                                        <input type="text" class="form-control" id="sustanciador" name="sustanciador" 
                                               value="{{ registro.get('SUSTANCIADOR', '') }}">
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="fecha_entrega_reparto" class="form-label">FECHA DE ENTREGA DEL REPARTO</label>
                                        <input type="date" class="form-control" id="fecha_entrega_reparto" name="fecha_entrega_reparto" 
                                               value="{{ registro.get('FECHA DE ENTREGA DEL REPARTO', '') }}">
                                    </div>
                                    <div class="col-md-4">
                                        <label for="revisor" class="form-label">REVISOR</label>
                                        <input type="text" class="form-control" id="revisor" name="revisor" 
                                               value="{{ registro.get('REVISOR', '') }}">
                                    </div>
                                    <div class="col-md-4">
                                        <label for="numero_carpetas" class="form-label">NÚMERO DE CARPETAS, FOLIOS Y CD</label>
                                        <input type="text" class="form-control" id="numero_carpetas" name="numero_carpetas" 
                                               value="{{ registro.get('NÚMERO DE CARPETAS, FOLIOS Y CD', '') }}">
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="etapa" class="form-label">ETAPA</label>
                                        <select class="form-select" id="etapa" name="etapa">
                                            <option value="">Seleccionar...</option>
                                            <option value="APERTURA" {{ "selected" if registro.get('ETAPA') == 'APERTURA' }}>APERTURA</option>
                                            <option value="Revision" {{ "selected" if registro.get('ETAPA') == 'Revision' }}>Revisión</option>
                                            <option value="Investigacion" {{ "selected" if registro.get('ETAPA') == 'Investigacion' }}>Investigación</option>
                                            <option value="Finalizado" {{ "selected" if registro.get('ETAPA') == 'Finalizado' }}>Finalizado</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="etapa_juridica" class="form-label">ETAPA JURÍDICA</label>
                                        <select class="form-select" id="etapa_juridica" name="etapa_juridica">
                                            <option value="">Seleccionar...</option>
                                            <option value="PRELIMINAR" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'PRELIMINAR' }}>PRELIMINAR</option>
                                            <option value="APERTURA" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'APERTURA' }}>APERTURA</option>
                                            <option value="PRUEBAS Y ALEGATOS" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'PRUEBAS Y ALEGATOS' }}>PRUEBAS Y ALEGATOS</option>
                                            <option value="DECISION" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'DECISION' }}>DECISION</option>
                                            <option value="RECURSO DE REPOSICION" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'RECURSO DE REPOSICION' }}>RECURSO DE REPOSICION</option>
                                            <option value="NULIDAD" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'NULIDAD' }}>NULIDAD</option>
                                            <option value="REVOCATORIA" {{ "selected" if registro.get('ETAPA_JURIDICA') == 'REVOCATORIA' }}>REVOCATORIA</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="descripcion_etapa" class="form-label">DESCRIPCIÓN ETAPA</label>
                                        <input type="text" class="form-control" id="descripcion_etapa" name="descripcion_etapa" 
                                               value="{{ registro.get('DESCRIPCION_ETAPA', '') }}">
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="direccion_pertenece" class="form-label">DIRECCIÓN A LA QUE PERTENECE</label>
                                        <input type="text" class="form-control" id="direccion_pertenece" name="direccion_pertenece" 
                                               value="{{ registro.get('DIRECCIÓN A LA QUE PERTENECE', '') }}">
                                    </div>

                                <div class="row form-compact">
                                    <div class="col-md-6">
                                        <label for="observaciones_generales" class="form-label">OBSERVACIONES GENERALES</label>
                                        <textarea class="form-control" id="observaciones_generales" name="observaciones_generales" rows="3">{{ registro.get('OBSERVACIONES GENERALES', '') }}</textarea>
                                    </div>
                                    <div class="col-md-6">
                                        <label for="estado_actual" class="form-label">ESTADO ACTUAL</label>
                                        <select class="form-select" id="estado_actual" name="estado_actual">
                                            <option value="">Seleccionar...</option>
                                            <option value="Pendiente" {{ "selected" if registro.get('ESTADO ACTUAL') == 'Pendiente' }}>Pendiente</option>
                                            <option value="En Proceso" {{ "selected" if registro.get('ESTADO ACTUAL') == 'En Proceso' }}>En Proceso</option>
                                            <option value="Completado" {{ "selected" if registro.get('ESTADO ACTUAL') == 'Completado' }}>Completado</option>
                                            <option value="Archivado" {{ "selected" if registro.get('ESTADO ACTUAL') == 'Archivado' }}>Archivado</option>
                                        </select>
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-4">
                                        <label for="observaciones" class="form-label">OBSERVACIONES</label>
                                        <textarea class="form-control" id="observaciones" name="observaciones" rows="2">{{ registro.get('OBSERVACIONES', '') }}</textarea>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="archivo_activo" class="form-label">ARCHIVO ACTIVO</label>
                                        <select class="form-select" id="archivo_activo" name="archivo_activo">
                                            <option value="">Seleccionar...</option>
                                            <option value="SI" {{ "selected" if registro.get('ARCHIVO_ACTIVO') == 'SI' }}>SI</option>
                                            <option value="NO" {{ "selected" if registro.get('ARCHIVO_ACTIVO') == 'NO' }}>NO</option>
                                        </select>
                                    </div>
                                    <div class="col-md-4">
                                        <label for="proceso" class="form-label">PROCESO</label>
                                        <input type="text" class="form-control" id="proceso" name="proceso" 
                                               value="{{ registro.get('PROCESO', '') }}">
                                    </div>
                                </div>

                                <div class="row form-compact">
                                    <div class="col-md-3">
                                        <label for="meses" class="form-label">MESES</label>
                                        <input type="number" class="form-control" id="meses" name="meses" 
                                               value="{{ registro.get('MESES', '') }}">
                                    </div>
                                    <div class="col-md-3">
                                        <label for="caducidad" class="form-label">CADUCIDAD</label>
                                        <input type="text" class="form-control" id="caducidad" name="caducidad" 
                                               value="{{ registro.get('CADUCIDAD', '') }}">
                                    </div>
                                    <div class="col-md-6">
                                        <label for="recurso_otros" class="form-label">RECURSO/OTROS</label>
                                        <input type="text" class="form-control" id="recurso_otros" name="recurso_otros" 
                                               value="{{ registro.get('RECURSO/OTROS', '') }}">
                                    </div>
                                </div>
                            </div>

                            <div class="d-grid gap-2 mt-4">
                                <button type="submit" class="btn btn-success btn-lg btn-submit">
                                    <i class="fas fa-save"></i> Guardar Cambios
                                </button>
                                <a href="/ver-datos" class="btn btn-secondary btn-lg">
                                    <i class="fas fa-times"></i> Cancelar
                                </a>
                            </div>
                        </form>
                    </div>
                </div>
            </div>

            <script>
                // Función para mostrar/ocultar campos de devolución
                function toggleDevolucionFields() {
                    const procedeDevolucion = document.getElementById('procede_devolucion').value;
                    const devolucionFields = document.getElementById('devolucionFields');
                    const camposDevolucion = ['causales_devolucion', 'memorando_devolucion', 'fecha_memorando_devolucion'];
                    
                    if (procedeDevolucion === 'SI') {
                        devolucionFields.style.display = 'block';
                        // Hacer obligatorios los campos de devolución
                        camposDevolucion.forEach(campo => {
                            document.getElementById(campo).required = true;
                        });
                    } else {
                        devolucionFields.style.display = 'none';
                        // Quitar obligatoriedad
                        camposDevolucion.forEach(campo => {
                            document.getElementById(campo).required = false;
                        });
                    }
                }

                // Validación del formulario
                (function () {
                    'use strict'
                    var forms = document.querySelectorAll('.needs-validation')
                    Array.prototype.slice.call(forms).forEach(function (form) {
                        form.addEventListener('submit', function (event) {
                            if (!form.checkValidity()) {
                                event.preventDefault()
                                event.stopPropagation()
                            } else {
                                event.preventDefault()
                                enviarFormulario()
                            }
                            form.classList.add('was-validated')
                        }, false)
                    })
                })()

                function enviarFormulario() {
                    const formData = new FormData(document.getElementById('dataForm'));
                    const alertContainer = document.getElementById('alertContainer');
                    
                    // Mostrar loading
                    alertContainer.className = 'alert alert-info alert-custom';
                    alertContainer.textContent = 'Guardando cambios...';
                    alertContainer.style.display = 'block';
                    
                    fetch('/actualizar-registro', {
                        method: 'POST',
                        body: formData
                    })
                    .then(response => {
                        if (response.redirected) {
                            window.location.href = response.url;
                        } else {
                            return response.json();
                        }
                    })
                    .then(data => {
                        if (data && data.success) {
                            alertContainer.className = 'alert alert-success alert-custom';
                            alertContainer.textContent = data.success;
                            alertContainer.style.display = 'block';
                            
                            setTimeout(() => {
                                window.location.href = '/ver-datos';
                            }, 2000);
                        } else if (data && data.error) {
                            alertContainer.className = 'alert alert-danger alert-custom';
                            alertContainer.textContent = data.error;
                            alertContainer.style.display = 'block';
                        }
                    })
                    .catch(error => {
                        alertContainer.className = 'alert alert-danger alert-custom';
                        alertContainer.textContent = 'Error de conexión con el servidor';
                        alertContainer.style.display = 'block';
                    });
                }

                // Inicializar estado de campos de devolución
                toggleDevolucionFields();
            </script>
        </body>
        </html>
        '''
        
        return render_template_string(EDITAR_HTML, registro_id=registro_id, registro=registro_dict)
        
    except Exception as e:
        return f"❌ Error al cargar edición: {str(e)}", 500
    
@app.route('/actualizar-registro', methods=['POST'])
def actualizar_registro():
    """Actualizar un registro existente con todos los campos"""
    try:
        registro_id = int(request.form.get('registro_id'))
        df = pd.read_excel(EXCEL_FILE)
        
        # Encontrar el índice del registro
        registro_index = df[df['N°'] == registro_id].index
        
        if registro_index.empty:
            return jsonify({'error': 'Registro no encontrado'}), 404
        
        # Validar campos obligatorios de la Sección 1
        campos_obligatorios = [
            'mes_recepcion', 'nurc', 'fecha_nurc', 'dependencia', 
            'vigilado', 'nit_cc', 'macromotivos', 'fecha_estimada_caducidad',
            'procede_devolucion', 'funcionario_revision', 'fecha_revision_solicitud'
        ]
        
        for campo in campos_obligatorios:
            if not request.form.get(campo):
                return jsonify({'error': f'El campo {campo} es obligatorio'}), 400
        
        # Validación condicional para devolución
        if request.form.get('procede_devolucion') == 'SI':
            campos_devolucion = ['causales_devolucion', 'memorando_devolucion', 'fecha_memorando_devolucion']
            for campo in campos_devolucion:
                if not request.form.get(campo):
                    return jsonify({'error': f'Cuando Procede Devolución es SI, el campo {campo} es obligatorio'}), 400
        
        # ACTUALIZAR TODOS LOS CAMPOS
        campos_actualizacion = {
            'MES_RECEPCION_INSUMOS': request.form.get('mes_recepcion'),
            'NURC': request.form.get('nurc'),
            'FECHA NURC': request.form.get('fecha_nurc'),
            'DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO': request.form.get('dependencia'),
            'VIGILADO': request.form.get('vigilado'),
            'NIT-CC': request.form.get('nit_cc'),
            'ASUNTO-OBSERVACIONES': request.form.get('asunto'),
            'MACROMOTIVOS': request.form.get('macromotivos'),
            'FECHA ESTIMADA CADUCIDAD': request.form.get('fecha_estimada_caducidad'),
            'PROCEDE DEVOLUCION': request.form.get('procede_devolucion'),
            'CAUSALES DEVOLUCION': request.form.get('causales_devolucion'),
            'MEMORANDO DEVOLUCION': request.form.get('memorando_devolucion'),
            'FECHA MEMORANDO DEVOLUCION': request.form.get('fecha_memorando_devolucion'),
            'FUNCIONARIO QUE REVISO SOLICITUD': request.form.get('funcionario_revision'),
            'FECHA REVISION SOLICITUD': request.form.get('fecha_revision_solicitud'),
            'NRO-INSUMO': request.form.get('nro_insumo'),
            'SIAD': request.form.get('siad'),
            'MOTIVO DE INVESTIGACIÓN': request.form.get('motivo_investigacion'),
            'SUSTANCIADOR': request.form.get('sustanciador'),
            'FECHA DE ENTREGA DEL REPARTO': request.form.get('fecha_entrega_reparto'),
            'REVISOR': request.form.get('revisor'),
            'NÚMERO DE CARPETAS, FOLIOS Y CD': request.form.get('numero_carpetas'),
            'ETAPA': request.form.get('etapa'),
            'ETAPA_JURIDICA': request.form.get('etapa_juridica'),
            'DESCRIPCION_ETAPA': request.form.get('descripcion_etapa'),
            'DIRECCIÓN A LA QUE PERTENECE': request.form.get('direccion_pertenece'),
            'OBSERVACIONES GENERALES': request.form.get('observaciones_generales'),
            'ESTADO ACTUAL': request.form.get('estado_actual'),
            'OBSERVACIONES': request.form.get('observaciones'),
            'ARCHIVO_ACTIVO': request.form.get('archivo_activo'),
            'PROCESO': request.form.get('proceso'),
            'MESES': request.form.get('meses'),
            'CADUCIDAD': request.form.get('caducidad'),
            'RECURSO/OTROS': request.form.get('recurso_otros')
        }
        
        # Actualizar cada campo
        for campo, valor in campos_actualizacion.items():
            df.at[registro_index[0], campo] = valor
        
        # Recalcular días faltantes y alerta
        dias_faltantes = calcular_dias_faltantes(request.form.get('fecha_estimada_caducidad'))
        alerta_caducidad = calcular_alerta_caducidad(dias_faltantes)
        
        df.at[registro_index[0], 'DÍAS QUE FALTAN POR CADUCAR'] = dias_faltantes
        df.at[registro_index[0], 'ALERTA CADUCIDAD'] = alerta_caducidad
        
        # Actualizar timestamp de modificación
        df.at[registro_index[0], 'timestamp_creacion'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Guardar
        df.to_excel(EXCEL_FILE, index=False)
        
        return jsonify({'success': '✅ Registro actualizado correctamente'})
        
    except Exception as e:
        return jsonify({'error': f'❌ Error al actualizar: {str(e)}'}), 500
    
@app.route('/ver-detalles')
def ver_detalles():
    """Ver detalles completos de un registro"""
    try:
        registro_id = int(request.args.get('id'))
        df = pd.read_excel(EXCEL_FILE)
        
        registro = df[df['N°'] == registro_id]
        
        if registro.empty:
            return "❌ Registro no encontrado", 404
        
        registro_dict = registro.iloc[0].to_dict()
        
        DETALLES_HTML = '''
        <!DOCTYPE html>
        <html lang="es">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Detalles Registro</title>
            <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.1.3/dist/css/bootstrap.min.css" rel="stylesheet">
        </head>
        <body>
            <nav class="navbar navbar-dark bg-info">
                <div class="container">
                    <span class="navbar-brand mb-0 h1">👁️ Detalles Registro #{{ registro_id }}</span>
                    <div>
                        <a href="/ver-datos" class="btn btn-light btn-sm">← Volver</a>
                        <a href="/editar-registro?id={{ registro_id }}" class="btn btn-warning btn-sm">✏️ Editar</a>
                    </div>
                </div>
            </nav>

            <div class="container mt-4">
                <div class="row">
                    <div class="col-12">
                        <div class="card">
                            <div class="card-header bg-primary text-white">
                                <h5 class="mb-0">Información General</h5>
                            </div>
                            <div class="card-body">
                                <div class="row">
                                    <div class="col-md-4">
                                        <strong>NURC:</strong> {{ registro.get('NURC', '') }}<br>
                                        <strong>VIGILADO:</strong> {{ registro.get('VIGILADO', '') }}<br>
                                        <strong>SIAD:</strong> {{ registro.get('SIAD', '') }}<br>
                                        <strong>INSUMO:</strong> {{ registro.get('NRO-INSUMO', '') }}
                                    </div>
                                    <div class="col-md-4">
                                        <strong>ESTADO:</strong> 
                                        <span class="badge bg-{{ 'success' if registro.get('ESTADO ACTUAL') == 'Completado' else 'warning' if registro.get('ESTADO ACTUAL') == 'En Proceso' else 'secondary' }}">
                                            {{ registro.get('ESTADO ACTUAL', '') }}
                                        </span><br>
                                        <strong>ALERTA:</strong> 
                                        <span class="badge bg-{{ 'danger' if registro.get('ALERTA CADUCIDAD') == 'ALTA PRIORIDAD' else 'warning' if registro.get('ALERTA CADUCIDAD') == 'ATENCIÓN' else 'success' }}">
                                            {{ registro.get('ALERTA CADUCIDAD', '') }}
                                        </span><br>
                                        <strong>DÍAS FALTANTES:</strong> {{ registro.get('DÍAS QUE FALTAN POR CADUCAR', '') }}
                                    </div>
                                    <div class="col-md-4">
                                        <strong>FECHA CADUCIDAD:</strong> {{ registro.get('FECHA ESTIMADA CADUCIDAD', '') }}<br>
                                        <strong>FECHA CREACIÓN:</strong> {{ registro.get('timestamp_creacion', '') }}
                                    </div>
                                </div>
                            </div>
                        </div>

                        <div class="card mt-3">
                            <div class="card-header bg-secondary text-white">
                                <h5 class="mb-0">Asunto y Observaciones</h5>
                            </div>
                            <div class="card-body">
                                <p><strong>ASUNTO:</strong><br>{{ registro.get('ASUNTO-OBSERVACIONES', '') }}</p>
                                <p><strong>OBSERVACIONES GENERALES:</strong><br>{{ registro.get('OBSERVACIONES GENERALES', '') }}</p>
                                <p><strong>OBSERVACIONES:</strong><br>{{ registro.get('OBSERVACIONES', '') }}</p>
                            </div>
                        </div>

                        <div class="card mt-3">
                            <div class="card-header bg-success text-white">
                                <h5 class="mb-0">Información Adicional</h5>
                            </div>
                            <div class="card-body">
                                <div class="row">
                                    <div class="col-md-6">
                                        <strong>DEPENDENCIA:</strong> {{ registro.get('DEPENDENCIA O ENTIDAD QUE REMITE EL DOCUMENTO', '') }}<br>
                                        <strong>NIT/CC:</strong> {{ registro.get('NIT-CC', '') }}<br>
                                        <strong>MACROMOTIVOS:</strong> {{ registro.get('MACROMOTIVOS', '') }}<br>
                                        <strong>PROCESO:</strong> {{ registro.get('PROCESO', '') }}
                                    </div>
                                    <div class="col-md-6">
                                        <strong>SUSTANCIADOR:</strong> {{ registro.get('SUSTANCIADOR', '') }}<br>
                                        <strong>REVISOR:</strong> {{ registro.get('REVISOR', '') }}<br>
                                        <strong>ETAPA:</strong> {{ registro.get('ETAPA', '') }}<br>
                                        <strong>DIRECCIÓN:</strong> {{ registro.get('DIRECCIÓN A LA QUE PERTENECE', '') }}
                                    </div>
                                </div>
                            </div>
                        </div>

                        <div class="mt-3 text-center">
                            <a href="/ver-datos" class="btn btn-secondary">← Volver a la lista</a>
                            <a href="/editar-registro?id={{ registro_id }}" class="btn btn-warning">✏️ Editar Registro</a>
                        </div>
                    </div>
                </div>
            </div>
        </body>
        </html>
        '''
        
        return render_template_string(DETALLES_HTML, registro_id=registro_id, registro=registro_dict)
        
    except Exception as e:
        return f"❌ Error al cargar detalles: {str(e)}", 500


@app.route('/eliminar-registro', methods=['DELETE'])
def eliminar_registro():
    """Eliminar un registro específico"""
    try:
        registro_id = int(request.args.get('id'))
        df = pd.read_excel(EXCEL_FILE)
        
        # Eliminar el registro
        df = df[df['N°'] != registro_id]
        
        # Reorganizar números
        df['N°'] = range(1, len(df) + 1)
        
        # Guardar
        df.to_excel(EXCEL_FILE, index=False)
        
        return jsonify({'success': 'Registro eliminado correctamente'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/productividad')
def productividad():
    """Página de control de productividad"""
    try:
        df_prod = pd.read_excel(PRODUCTIVIDAD_FILE)
        
        # Separar sustanciadores y revisores (con validación para archivos vacíos)
        if len(df_prod) == 0:
            sustanciadores = []
            revisores = []
        else:
            sustanciadores = df_prod[df_prod['TIPO_FUNCIONARIO'] == 'SUSTANCIADOR'].to_dict('records')
            revisores = df_prod[df_prod['TIPO_FUNCIONARIO'] == 'REVISOR'].to_dict('records')
        
        return render_template_string(PRODUCTIVIDAD_HTML_COMPLETO, 
                                    sustanciadores=sustanciadores,
                                    revisores=revisores)
        
    except Exception as e:
        return f"❌ Error al cargar productividad: {e}"

@app.route('/actualizar-productividad', methods=['POST'])
def actualizar_productividad():
    """Actualizar campos de productividad"""
    try:
        data = request.get_json()
        registro_id = int(data['id'])
        campo = data['campo']
        valor = data['valor']
        
        df_prod = pd.read_excel(PRODUCTIVIDAD_FILE)
        
        # Encontrar el registro
        registro_index = df_prod[df_prod['ID'] == registro_id].index
        
        if registro_index.empty:
            return jsonify({'error': 'Registro no encontrado'}), 404
        
        # Actualizar el campo
        df_prod.at[registro_index[0], campo] = valor
        df_prod.at[registro_index[0], 'TIMESTAMP_ACTUALIZACION'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Recalcular días hábiles si se actualizó una fecha
        if campo in ['FECHA_ENTREGA_REVISION', 'FECHA_ENTREGA_DIRECTOR']:
            fecha_inicio = df_prod.at[registro_index[0], 'FECHA_ENTREGA_REPARTO']
            fecha_fin = valor
            
            if fecha_inicio and fecha_fin:
                dias_habiles = calcular_dias_habiles(fecha_inicio, fecha_fin)
                df_prod.at[registro_index[0], 'DIAS_HABILES_TRABAJADOS'] = dias_habiles
        
        # Guardar
        df_prod.to_excel(PRODUCTIVIDAD_FILE, index=False)
        
        return jsonify({'success': 'Campo actualizado correctamente'})
        
    except Exception as e:
        return jsonify({'error': f'Error al actualizar: {str(e)}'}), 500

if __name__ == '__main__':
    init_excel()
    init_productividad_excel()
    print("🚀 Sistema de Control de Insumos iniciado")
    print("📝 Formulario: http://localhost:5003")
    print("📊 Dashboard: http://localhost:5003/dashboard")
    print("👥 Productividad: http://localhost:5003/productividad")
    print("📋 Ver datos: http://localhost:5003/ver-datos")
    print("💾 Archivo Excel: control_insumos.xlsx")
    print("📈 Archivo Productividad: productividad.xlsx")
    app.run(debug=True, host='0.0.0.0', port=5003)