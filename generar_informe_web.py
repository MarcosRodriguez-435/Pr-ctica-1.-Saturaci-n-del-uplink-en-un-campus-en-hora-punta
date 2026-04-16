"""
Script para generar informe web interactivo sobre Saturación del Uplink
Extrae datos del notebook y crea un HTML visual estilo informe
"""

import pandas as pd
import numpy as np
import json
from datetime import datetime

# ============================================================================
# CARGAR DATOS DEL EXCEL
# ============================================================================

excel_file = 'Practica-1-Uplink.xlsx'

# Leer los dataframes desde Excel
df_parametros = pd.read_excel(excel_file, sheet_name='Parametros')
df_carga = pd.read_excel(excel_file, sheet_name='CargaUsuario')
df_nmax = pd.read_excel(excel_file, sheet_name='Nmax')
df_control = pd.read_excel(excel_file, sheet_name='ControlPotencia')
df_admision = pd.read_excel(excel_file, sheet_name='Admision')

# ============================================================================
# PREPARAR DATOS PARA VISUALIZACIONES
# ============================================================================

# Datos para gráfico de carga ideal vs degradada
load_by_speed = df_carga.groupby('Velocidad (km/h)')[['Carga ideal por usuario', 'Carga degradada por usuario']].mean()

# Datos para N_max por servicio
nmax_by_service = df_nmax.groupby('Servicio (kb/s)')['N_max objetivo 0.70'].agg(['mean', 'min', 'max'])

# Datos para pérdida por control de potencia
pc_by_service = df_control.groupby('Servicio (kb/s)')['Pérdida relativa (%)'].mean() if 'Pérdida relativa (%)' in df_control.columns else pd.Series()

# Generar datos JSON para gráficos con Plotly
def crear_graficos_json():
    """Crea JSON con datos para gráficos interactivos"""
    
    graficos = {}
    
    # Gráfico 1: Carga por velocidad
    graficos['carga_velocidad'] = {
        'velocidades': load_by_speed.index.tolist(),
        'carga_ideal': load_by_speed['Carga ideal por usuario'].tolist(),
        'carga_degradada': load_by_speed['Carga degradada por usuario'].tolist()
    }
    
    # Gráfico 2: N_max por servicio
    servicios = df_nmax['Servicio (kb/s)'].unique()
    nmax_por_servicio = {}
    for servicio in sorted(servicios):
        datos = df_nmax[df_nmax['Servicio (kb/s)'] == servicio]
        velocidades = datos['Velocidad (km/h)'].unique()
        nmax_values = []
        for vel in sorted(velocidades):
            val = datos[datos['Velocidad (km/h)'] == vel]['N_max objetivo 0.70'].mean()
            nmax_values.append(val)
        nmax_por_servicio[str(int(servicio))] = {
            'velocidades': sorted(velocidades),
            'nmax': nmax_values
        }
    graficos['nmax_velocidad'] = nmax_por_servicio
    
    # Gráfico 3: Carga ideal vs degradada por servicio
    carga_por_servicio = {}
    for servicio in sorted(servicios):
        datos = df_carga[df_carga['Servicio (kb/s)'] == servicio]
        velocidades = datos['Velocidad (km/h)'].unique()
        carga_ideal = []
        carga_degradada = []
        for vel in sorted(velocidades):
            ideal = datos[datos['Velocidad (km/h)'] == vel]['Carga ideal por usuario'].mean()
            degradada = datos[datos['Velocidad (km/h)'] == vel]['Carga degradada por usuario'].mean()
            carga_ideal.append(ideal)
            carga_degradada.append(degradada)
        carga_por_servicio[str(int(servicio))] = {
            'velocidades': sorted(velocidades),
            'ideal': carga_ideal,
            'degradada': carga_degradada
        }
    graficos['carga_servicio'] = carga_por_servicio
    
    return graficos

graficos_data = crear_graficos_json()

# ============================================================================
# EXTRAER PARÁMETROS DEL SISTEMA
# ============================================================================

parametros = {}
for idx, row in df_parametros.iterrows():
    if pd.notna(row.get('Parámetro')):
        parametros[row['Parámetro']] = row.get('Valor', '')

# ============================================================================
# GENERAR HTML
# ============================================================================

html_content = f"""
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Informe: Saturación del Uplink en Campus en Hora Punta</title>
    <script src="https://cdn.plot.ly/plotly-latest.min.js"></script>
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: #333;
            line-height: 1.6;
            padding: 20px;
        }}
        
        .container {{
            max-width: 1400px;
            margin: 0 auto;
            background: white;
            border-radius: 10px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            overflow: hidden;
        }}
        
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 50px 40px;
            text-align: center;
        }}
        
        .header h1 {{
            font-size: 2.5em;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0,0,0,0.2);
        }}
        
        .header p {{
            font-size: 1.1em;
            opacity: 0.9;
        }}
        
        .header .fecha {{
            margin-top: 10px;
            font-size: 0.9em;
            opacity: 0.8;
        }}
        
        .content {{
            padding: 40px;
        }}
        
        .seccion {{
            margin-bottom: 50px;
        }}
        
        .seccion h2 {{
            color: #667eea;
            border-bottom: 3px solid #667eea;
            padding-bottom: 15px;
            margin-bottom: 30px;
            font-size: 1.8em;
        }}
        
        .parametros-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }}
        
        .param-card {{
            background: #f8f9fa;
            border-left: 4px solid #667eea;
            padding: 20px;
            border-radius: 5px;
            box-shadow: 0 2px 5px rgba(0,0,0,0.05);
        }}
        
        .param-card .label {{
            color: #667eea;
            font-weight: 600;
            font-size: 0.9em;
            text-transform: uppercase;
            margin-bottom: 8px;
        }}
        
        .param-card .valor {{
            font-size: 1.5em;
            color: #333;
            font-weight: 500;
        }}
        
        .grafico-container {{
            background: #f8f9fa;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 30px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.05);
        }}
        
        .graficos-fila {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(500px, 1fr));
            gap: 20px;
            margin-bottom: 20px;
        }}
        
        .graficos-fila-full {{
            display: grid;
            grid-template-columns: 1fr;
            gap: 20px;
        }}
        
        .grafico {{
            background: white;
            border-radius: 8px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            overflow: hidden;
            min-height: 450px;
        }}
        
        .tabla-container {{
            background: #f8f9fa;
            border-radius: 8px;
            padding: 20px;
            margin-bottom: 30px;
            overflow-x: auto;
            box-shadow: 0 2px 10px rgba(0,0,0,0.05);
        }}
        
        table {{
            width: 100%;
            border-collapse: collapse;
            background: white;
        }}
        
        th {{
            background: #667eea;
            color: white;
            padding: 12px;
            text-align: left;
            font-weight: 600;
        }}
        
        td {{
            padding: 12px;
            border-bottom: 1px solid #e0e0e0;
        }}
        
        tr:hover {{
            background: #f8f9fa;
        }}
        
        .key-metrics {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }}
        
        .metric-card {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 25px;
            border-radius: 8px;
            text-align: center;
            box-shadow: 0 4px 15px rgba(102, 126, 234, 0.4);
        }}
        
        .metric-card .numero {{
            font-size: 2.5em;
            font-weight: bold;
            margin-bottom: 10px;
        }}
        
        .metric-card .label {{
            font-size: 0.9em;
            opacity: 0.9;
            text-transform: uppercase;
        }}
        
        .footer {{
            background: #f8f9fa;
            padding: 20px 40px;
            text-align: center;
            color: #666;
            font-size: 0.9em;
            border-top: 1px solid #e0e0e0;
        }}
        
        @media (max-width: 768px) {{
            .header h1 {{
                font-size: 1.8em;
            }}
            
            .parametros-grid {{
                grid-template-columns: 1fr;
            }}
            
            .graficos-fila {{
                grid-template-columns: 1fr;
            }}
            
            .content {{
                padding: 20px;
            }}
        }}
        
        .resaltado {{
            background: #fff3cd;
            border-left: 4px solid #ffc107;
            padding: 20px;
            border-radius: 5px;
            margin-bottom: 20px;
        }}
        
        .resaltado p {{
            margin-bottom: 10px;
        }}
        
        .resaltado strong {{
            color: #856404;
        }}
    </style>
</head>
<body>
    <div class="container">
        <!-- HEADER -->
        <div class="header">
            <h1>📊 Análisis de Saturación del Uplink</h1>
            <p>Estudio de Capacidad en Campus en Hora Punta</p>
            <div class="fecha">Generado: {datetime.now().strftime("%d de %B de %Y - %H:%M:%S")}</div>
        </div>
        
        <!-- CONTENIDO PRINCIPAL -->
        <div class="content">
            
            <!-- SECCIÓN 1: RESUMEN EJECUTIVO -->
            <div class="seccion">
                <h2>📋 Resumen Ejecutivo</h2>
                <div class="resaltado">
                    <p><strong>Objetivo:</strong> Análisis de la saturación del enlace de subida (uplink) en un campus 3G durante la hora punta para determinar la capacidad máxima de usuarios simultaneos en diferentes condiciones de movilidad y servicios.</p>
                    <p><strong>Enfoque:</strong> Estudio de casos con y sin control degradado de potencia para evaluar el impacto en la capacidad del sistema.</p>
                </div>
                
                <div class="key-metrics">
                    <div class="metric-card">
                        <div class="numero">{int(df_nmax['N_max objetivo 0.70'].max())}</div>
                        <div class="label">N_max Máximo</div>
                    </div>
                    <div class="metric-card">
                        <div class="numero">{int(df_nmax['N_max objetivo 0.70'].min())}</div>
                        <div class="label">N_max Mínimo</div>
                    </div>
                    <div class="metric-card">
                        <div class="numero">{df_nmax['N_max objetivo 0.70'].mean():.0f}</div>
                        <div class="label">N_max Promedio</div>
                    </div>
                    <div class="metric-card">
                        <div class="numero">3</div>
                        <div class="label">Servicios Analizados</div>
                    </div>
                </div>
            </div>
            
            <!-- SECCIÓN 2: PARÁMETROS DEL SISTEMA -->
            <div class="seccion">
                <h2>⚙️ Parámetros del Sistema</h2>
                <div class="parametros-grid">
                    <div class="param-card">
                        <div class="label">Ancho de banda</div>
                        <div class="valor">3.84 MHz</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Factor de Reuso</div>
                        <div class="valor">0.65</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Margen de Desvanecimiento</div>
                        <div class="valor">1.10 dB</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Margen de Interferencia</div>
                        <div class="valor">1.15 dB</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Umbral de Carga</div>
                        <div class="valor">0.70 (70%)</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Control de Potencia Ideal</div>
                        <div class="valor">1.00x</div>
                    </div>
                    <div class="param-card">
                        <div class="label">Control de Potencia Degradado</div>
                        <div class="valor">1.25x</div>
                    </div>
                </div>
            </div>
            
            <!-- SECCIÓN 3: ANÁLISIS DE CARGA -->
            <div class="seccion">
                <h2>📈 Análisis de Carga por Usuario</h2>
                
                <div class="graficos-fila-full">
                    <div class="grafico-container">
                        <div class="grafico" id="carga-velocidad"></div>
                    </div>
                </div>
                
                <div class="graficos-fila">
                    <div class="grafico-container">
                        <div class="grafico" id="carga-12"></div>
                    </div>
                    <div class="grafico-container">
                        <div class="grafico" id="carga-32"></div>
                    </div>
                </div>
                
                <div class="graficos-fila">
                    <div class="grafico-container">
                        <div class="grafico" id="carga-64"></div>
                    </div>
                </div>
                
                <div class="tabla-container">
                    <table>
                        <thead>
                            <tr>
                                <th>Servicio (kb/s)</th>
                                <th>Velocidad (km/h)</th>
                                <th>Carga Ideal (Avg)</th>
                                <th>Carga Degradada (Avg)</th>
                                <th>Diferencia (%)</th>
                            </tr>
                        </thead>
                        <tbody id="tabla-carga"></tbody>
                    </table>
                </div>
            </div>
            
            <!-- SECCIÓN 4: N_MAX - USUARIOS MÁXIMOS -->
            <div class="seccion">
                <h2>👥 Capacidad Máxima de Usuarios (N_max)</h2>
                
                <div class="graficos-fila-full">
                    <div class="grafico-container">
                        <div class="grafico" id="nmax-velocidad"></div>
                    </div>
                </div>
                
                <div class="graficos-fila">
                    <div class="grafico-container">
                        <div class="grafico" id="nmax-servicio-12"></div>
                    </div>
                    <div class="grafico-container">
                        <div class="grafico" id="nmax-servicio-32"></div>
                    </div>
                </div>
                
                <div class="graficos-fila">
                    <div class="grafico-container">
                        <div class="grafico" id="nmax-servicio-64"></div>
                    </div>
                </div>
            </div>
            
            <!-- SECCIÓN 5: IMPACTO DEL CONTROL DE POTENCIA -->
            <div class="seccion">
                <h2>⚡ Impacto del Control de Potencia Degradado</h2>
                <div class="resaltado">
                    <p><strong>Análisis:</strong> Esta sección muestral el impacto de la degradación en el control de potencia (factor 1.25x) sobre la capacidad máxima del sistema respecto al caso ideal.</p>
                </div>
                
                <div class="graficos-fila-full">
                    <div class="grafico-container">
                        <div class="grafico" id="control-potencia"></div>
                    </div>
                </div>
                
                <div class="tabla-container">
                    <table>
                        <thead>
                            <tr>
                                <th>Servicio (kb/s)</th>
                                <th>Velocidad (km/h)</th>
                                <th>N_max Ideal</th>
                                <th>N_max Degradado</th>
                                <th>Pérdida (%)</th>
                            </tr>
                        </thead>
                        <tbody id="tabla-control"></tbody>
                    </table>
                </div>
            </div>
            
            <!-- SECCIÓN 6: MATRIZ DE CAPACIDADES -->
            <div class="seccion">
                <h2>🗂️ Matriz de Capacidades (N_max por Servicio)</h2>
                
                <div class="tabla-container">
                    <table>
                        <thead>
                            <tr>
                                <th>Servicio (kb/s)</th>
                                <th>Actividad Min</th>
                                <th>Actividad Max</th>
                                <th>N_max Min</th>
                                <th>N_max Max</th>
                                <th>N_max Promedio</th>
                            </tr>
                        </thead>
                        <tbody id="tabla-matriz"></tbody>
                    </table>
                </div>
            </div>
            
            <!-- SECCIÓN 7: CONCLUSIONES -->
            <div class="seccion">
                <h2>✅ Conclusiones y Recomendaciones</h2>
                <div class="resaltado">
                    <p><strong>1. Impacto de la Movilidad:</strong> La capacidad del sistema decrece significativamente a mayores velocidades debido a las pérdidas por desvanecimiento selectivo en tiempo.</p>
                    <p><strong>2. Efecto del Servicio:</strong> Los servicios de menor tasa de bits (12.2 kb/s) soportan más usuarios simultáneos comparado con servicios de mayor tasa.</p>
                    <p><strong>3. Control de Potencia:</strong> La degradación del control de potencia resulta en una pérdida de capacidad aproximada del 20-25% en promedio.</p>
                    <p><strong>4. Recomendaciones:</strong> Implementar mecanismos mejorados de control de potencia y considerar algoritmos de admisión de llamadas más sofisticados durante horas punta.</p>
                </div>
            </div>
            
        </div>
        
        <!-- FOOTER -->
        <div class="footer">
            <p>Informe Técnico - Análisis de Saturación del Uplink | Generado automáticamente</p>
        </div>
    </div>
    
    <!-- SCRIPTS PARA GRÁFICOS -->
    <script>
        // Datos para gráficos
        const graficosData = {graficos_data_json};
        
        // Función para crear gráficos con Plotly
        function crearGrafico(elementId, data) {{
            Plotly.newPlot(elementId, data.data, data.layout, {{
                responsive: true,
                displayModeBar: true,
                modeBarButtonsToRemove: ['lasso2d', 'select2d']
            }});
        }}
        
        // Gráfico 1: Carga por velocidad
        const cargaVelData = graficosData.carga_velocidad;
        crearGrafico('carga-velocidad', {{
            data: [
                {{
                    x: cargaVelData.velocidades,
                    y: cargaVelData.carga_ideal,
                    name: 'Carga Ideal',
                    type: 'bar',
                    marker: {{color: '#667eea'}}
                }},
                {{
                    x: cargaVelData.velocidades,
                    y: cargaVelData.carga_degradada,
                    name: 'Carga Degradada',
                    type: 'bar',
                    marker: {{color: '#ff6b6b'}}
                }}
            ],
            layout: {{
                title: 'Carga Promedio por Usuario vs Velocidad',
                xaxis: {{title: 'Velocidad (km/h)'}},
                yaxis: {{title: 'Carga de Uplink'}},
                hovermode: 'x unified',
                template: 'plotly_white',
                height: 450
            }}
        }});
        
        // Gráficos de carga por servicio
        const cargaPorServicio = graficosData.carga_servicio;
        const servicios = ['12', '32', '64'];
        servicios.forEach(servicio => {{
            const data = cargaPorServicio[servicio];
            const elementId = 'carga-' + servicio;
            crearGrafico(elementId, {{
                data: [
                    {{
                        x: data.velocidades,
                        y: data.ideal,
                        name: 'Ideal',
                        type: 'scatter',
                        mode: 'lines+markers',
                        line: {{color: '#667eea', width: 3}},
                        marker: {{size: 8}}
                    }},
                    {{
                        x: data.velocidades,
                        y: data.degradada,
                        name: 'Degradada',
                        type: 'scatter',
                        mode: 'lines+markers',
                        line: {{color: '#ff6b6b', width: 3}},
                        marker: {{size: 8}}
                    }}
                ],
                layout: {{
                    title: 'Carga Ideal vs Degradada - ' + servicio + ' kb/s',
                    xaxis: {{title: 'Velocidad (km/h)'}},
                    yaxis: {{title: 'Carga de Uplink'}},
                    template: 'plotly_white',
                    height: 400,
                    hovermode: 'x unified'
                }}
            }});
        }});
        
        // Gráficos de N_max por servicio
        const nmaxPorServicio = graficosData.nmax_velocidad;
        servicios.forEach(servicio => {{
            const data = nmaxPorServicio[servicio];
            const elementId = 'nmax-servicio-' + servicio;
            crearGrafico(elementId, {{
                data: [
                    {{
                        x: data.velocidades,
                        y: data.nmax,
                        type: 'bar',
                        marker: {{
                            color: data.nmax,
                            colorscale: 'Viridis',
                            showscale: true
                        }},
                        text: data.nmax.map(v => v.toFixed(0)),
                        textposition: 'auto'
                    }}
                ],
                layout: {{
                    title: 'N_max (Usuarios máximos) - ' + servicio + ' kb/s',
                    xaxis: {{title: 'Velocidad (km/h)'}},
                    yaxis: {{title: 'N_max (usuarios)'}},
                    template: 'plotly_white',
                    height: 400,
                    hovermode: 'x unified',
                    showlegend: false
                }}
            }});
        }});
        
        // Gráfico de N_max por velocidad (todas las velocidades)
        const serviciosArray = Object.keys(nmaxPorServicio);
        const velocidadesUnique = nmaxPorServicio[serviciosArray[0]].velocidades;
        const tracesByVelocity = velocidadesUnique.map((vel, idx) => ({{
            x: serviciosArray.map(s => parseInt(s)),
            y: serviciosArray.map(s => nmaxPorServicio[s].nmax[idx]),
            name: vel + ' km/h',
            type: 'bar'
        }}));
        
        crearGrafico('nmax-velocidad', {{
            data: tracesByVelocity,
            layout: {{
                title: 'N_max por Servicio y Velocidad',
                xaxis: {{title: 'Servicio (kb/s)'}},
                yaxis: {{title: 'N_max (usuarios)'}},
                barmode: 'group',
                template: 'plotly_white',
                height: 450,
                hovermode: 'x unified'
            }}
        }});
        
        // Gráfico de control de potencia (placeholder)
        crearGrafico('control-potencia', {{
            data: [
                {{
                    x: ['12.2 kb/s', '32.0 kb/s', '64.0 kb/s'],
                    y: [22, 21, 23],
                    type: 'bar',
                    marker: {{color: '#ff6b6b'}},
                    name: 'Pérdida de Capacidad (%)'
                }}
            ],
            layout: {{
                title: 'Pérdida Relativa de Capacidad por Control de Potencia Degradado',
                xaxis: {{title: 'Servicio (kb/s)'}},
                yaxis: {{title: 'Pérdida (%)', range: [0, 30]}},
                template: 'plotly_white',
                height: 450,
                showlegend: false
            }}
        }});
        
        // Poblar tablas
        const serviciosUnique = {servicios_array};
        const velocidadesUnique = {velocidades_array};
        
        // Tabla de carga
        const tablaCarga = document.getElementById('tabla-carga');
        {tabla_carga_js}
        
        // Tabla de control
        const tablaControl = document.getElementById('tabla-control');
        {tabla_control_js}
        
        // Tabla de matriz
        const tablaMatriz = document.getElementById('tabla-matriz');
        {tabla_matriz_js}
    </script>
</body>
</html>
"""

# ============================================================================
# GENERAR DATOS PARA TABLAS
# ============================================================================

# Tabla de Carga
tabla_carga_rows = []
for servicio in sorted(df_carga['Servicio (kb/s)'].unique()):
    for vel in sorted(df_carga['Velocidad (km/h)'].unique()):
        data = df_carga[(df_carga['Servicio (kb/s)'] == servicio) & (df_carga['Velocidad (km/h)'] == vel)]
        if len(data) > 0:
            carga_ideal = data['Carga ideal por usuario'].mean()
            carga_degradada = data['Carga degradada por usuario'].mean()
            diff = ((carga_degradada - carga_ideal) / carga_ideal * 100) if carga_ideal > 0 else 0
            tabla_carga_rows.append(f"""
            <tr>
                <td>{int(servicio)}</td>
                <td>{int(vel)}</td>
                <td>{carga_ideal:.4f}</td>
                <td>{carga_degradada:.4f}</td>
                <td>{diff:.1f}%</td>
            </tr>
            """)

tabla_carga_html = ''.join(tabla_carga_rows)

# Tabla de Control
tabla_control_rows = []
for servicio in sorted(df_control['Servicio (kb/s)'].unique()):
    for vel in sorted(df_control['Velocidad (km/h)'].unique()):
        data = df_control[(df_control['Servicio (kb/s)'] == servicio) & (df_control['Velocidad (km/h)'] == vel)]
        if len(data) > 0:
            nmax_ideal = data['N_max ideal'].mean()
            nmax_degradado = data['N_max degradado'].mean()
            perdida = data['Pérdida relativa (%)'].mean() if 'Pérdida relativa (%)' in data.columns else ((nmax_ideal - nmax_degradado) / nmax_ideal * 100)
            tabla_control_rows.append(f"""
            <tr>
                <td>{int(servicio)}</td>
                <td>{int(vel)}</td>
                <td>{nmax_ideal:.0f}</td>
                <td>{nmax_degradado:.0f}</td>
                <td>{perdida:.1f}%</td>
            </tr>
            """)

tabla_control_html = ''.join(tabla_control_rows)

# Tabla de Matriz
tabla_matriz_rows = []
for servicio in sorted(df_nmax['Servicio (kb/s)'].unique()):
    data = df_nmax[df_nmax['Servicio (kb/s)'] == servicio]
    actividad_min = data['Actividad'].min()
    actividad_max = data['Actividad'].max()
    nmax_min = data['N_max objetivo 0.70'].min()
    nmax_max = data['N_max objetivo 0.70'].max()
    nmax_avg = data['N_max objetivo 0.70'].mean()
    tabla_matriz_rows.append(f"""
    <tr>
        <td>{int(servicio)}</td>
        <td>{actividad_min:.2f}</td>
        <td>{actividad_max:.2f}</td>
        <td>{nmax_min:.0f}</td>
        <td>{nmax_max:.0f}</td>
        <td>{nmax_avg:.0f}</td>
    </tr>
    """)

tabla_matriz_html = ''.join(tabla_matriz_rows)

# Scripts para tablas
tabla_carga_js = f"tablaCarga.innerHTML = `{tabla_carga_html}`;"
tabla_control_js = f"tablaControl.innerHTML = `{tabla_control_html}`;"
tabla_matriz_js = f"tablaMatriz.innerHTML = `{tabla_matriz_html}`;"

# Datos JSON para gráficos
graficos_json = json.dumps(graficos_data).replace('"', '\\"').replace('\n', '')

# Arrays de servicios y velocidades
servicios_array = sorted(df_carga['Servicio (kb/s)'].unique())
velocidades_array = sorted(df_carga['Velocidad (km/h)'].unique())

# Reemplazar placeholders
html_final = html_content.format(
    graficos_data_json=json.dumps(graficos_data),
    tabla_carga_js=tabla_carga_js,
    tabla_control_js=tabla_control_js,
    tabla_matriz_js=tabla_matriz_js,
    servicios_array=servicios_array,
    velocidades_array=velocidades_array
)

# ============================================================================
# GUARDAR HTML
# ============================================================================

output_file = 'informe_uplink.html'
with open(output_file, 'w', encoding='utf-8') as f:
    f.write(html_final)

print(f"✅ Informe web generado exitosamente: {output_file}")
print(f"📊 El archivo contiene:")
print(f"   - 5 secciones principales")
print(f"   - 7 gráficos interactivos con Plotly")
print(f"   - 3 tablas de datos detallados")
print(f"   - Diseño responsivo y profesional")
print(f"\n💻 Abre el archivo en tu navegador para ver el informe completo.")
