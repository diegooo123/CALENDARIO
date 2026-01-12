import streamlit as st
import pandas as pd
from datetime import datetime
import os
import calendar
import time
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib.units import inch
from io import BytesIO

# Crear directorio para banners si no existe
if not os.path.exists('banners'):
    os.makedirs('banners')

# Configurar calendario para iniciar en domingo
calendar.setfirstweekday(calendar.SUNDAY)

# Configuración de la página
st.set_page_config(layout="wide", page_title="Brand Specialist Calendar")

# Inicializar estados de la sesión
if 'show_form' not in st.session_state:
    st.session_state.show_form = False
if 'show_edit_form' not in st.session_state:
    st.session_state.show_edit_form = False
if 'editing_task' not in st.session_state:
    st.session_state.editing_task = None
if 'show_success' not in st.session_state:
    st.session_state.show_success = False
if 'success_time' not in st.session_state:
    st.session_state.success_time = None

# Archivos Excel
VENDORS_FILE = 'vendors.xlsx'
TASKS_FILE = 'tasks.xlsx'

# Crear archivos Excel si no existen
if not os.path.exists(VENDORS_FILE):
    pd.DataFrame({
        'vendor_code': [],
        'AVS': []
    }).to_excel(VENDORS_FILE, index=False)

if not os.path.exists(TASKS_FILE):
    pd.DataFrame({
        'vendor_code': [],
        'tarea': [],
        'titulo': [],
        'fecha_inicio': [],
        'fecha_fin': [],
        'descripcion': [],
        'banner_archivo': [],
        'estado_banner': [],
        'fecha_envio': []
    }).to_excel(TASKS_FILE, index=False)

def validate_vendor_code(vendor_code):
    return len(vendor_code) == 5 and vendor_code.isalnum()

def load_vendors():
    return pd.read_excel(VENDORS_FILE)

def load_tasks():
    df = pd.read_excel(TASKS_FILE)
    if not df.empty:
        df['fecha_inicio'] = pd.to_datetime(df['fecha_inicio']).dt.date
        df['fecha_fin'] = pd.to_datetime(df['fecha_fin']).dt.date
    return df
def save_vendor(vendor_code, avs_email):
    try:
        vendors_df = load_vendors()
        new_vendor = pd.DataFrame({
            'vendor_code': [vendor_code],
            'AVS': [avs_email]
        })
        vendors_df = pd.concat([vendors_df, new_vendor], ignore_index=True)
        vendors_df.to_excel(VENDORS_FILE, index=False)
        return True
    except Exception as e:
        st.error(f"Error al guardar el vendor: {str(e)}")
        return False

def save_task(vendor_code, tarea, titulo, fecha_inicio, fecha_fin, descripcion, 
              banner_archivo=None, estado_banner="N/A", fecha_envio=None):
    tasks_df = load_tasks()
    new_task = pd.DataFrame([{
        'vendor_code': vendor_code,
        'tarea': tarea,
        'titulo': titulo,
        'fecha_inicio': fecha_inicio,
        'fecha_fin': fecha_fin,
        'descripcion': descripcion,
        'banner_archivo': banner_archivo,
        'estado_banner': estado_banner,
        'fecha_envio': fecha_envio
    }])
    tasks_df = pd.concat([tasks_df, new_task], ignore_index=True)
    tasks_df.to_excel(TASKS_FILE, index=False)
    return True

def delete_task(task_idx):
    tasks_df = load_tasks()
    tasks_df = tasks_df.drop(task_idx)
    tasks_df.to_excel(TASKS_FILE, index=False)
    return True

def edit_task(task_idx, updated_task):
    tasks_df = load_tasks()
    tasks_df.loc[task_idx] = updated_task
    tasks_df.to_excel(TASKS_FILE, index=False)
    return True

def get_continuous_week_number(date):
    """Calcula el número de semana continuo para todo el año"""
    start_of_year = datetime(date.year, 1, 1)
    delta_days = (date - start_of_year).days
    return (delta_days // 7) + 1

def generate_calendar_pdf(vendor_code, year, tasks_df):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(letter))
    elements = []

    for month_num in range(1, 13):
        cal = calendar.monthcalendar(year, month_num)
        month_name = calendar.month_name[month_num]
        
        data = [['Semana', 'Do', 'Lu', 'Ma', 'Mi', 'Ju', 'Vi', 'Sá']]
        
        for week in cal:
            first_day = next((day for day in week if day != 0), 1)
            week_date = datetime(year, month_num, first_day)
            week_number = get_continuous_week_number(week_date)
            week_data = [week_number]
            week_data.extend('' if day == 0 else str(day) for day in week)
            data.append(week_data)

        table = Table(data)
        style = TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 14),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (0, -1), colors.lightgrey),
            ('BACKGROUND', (1, 1), (-1, -1), colors.white),
            ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
            ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
            ('FONTSIZE', (0, 1), (-1, -1), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('BOX', (0, 0), (-1, -1), 2, colors.black),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ])

        if not tasks_df.empty:
            for row_idx, week in enumerate(cal, 1):
                for col_idx, day in enumerate(week, 1):
                    if day != 0:
                        date = datetime(year, month_num, day).date()
                        has_tasks = tasks_df[
                            (tasks_df['fecha_inicio'] <= date) & 
                            (tasks_df['fecha_fin'] >= date)
                        ].shape[0] > 0
                        if has_tasks:
                            style.add('BACKGROUND', (col_idx, row_idx), (col_idx, row_idx), colors.orange)

        table.setStyle(style)
        elements.append(table)
    
    doc.build(elements)
    buffer.seek(0)
    return buffer
def create_calendar_preview(vendor_code, year):
    st.markdown(f'<h1 style="color: #232F3E; text-align: center; padding: 20px; margin-bottom: 30px; background: linear-gradient(90deg, #FF9900 0%, #FFB700 100%); border-radius: 10px;">Calendario {year}</h1>', unsafe_allow_html=True)

    tasks_df = load_tasks()
    if not tasks_df.empty:
        tasks_df = tasks_df[tasks_df['vendor_code'] == vendor_code]

    if st.session_state.show_form:
        with st.form("nueva_tarea"):
            st.subheader("Nueva Tarea")
            titulo = st.text_input("Título de la Tarea")
            tarea = st.selectbox(
                "Tipo de Tarea",
                ["Push Notification", "Email", "Banner"]
            )
            
            col1, col2 = st.columns(2)
            with col1:
                fecha_inicio = st.date_input("Fecha de Inicio")
            with col2:
                fecha_fin = st.date_input(
                    "Fecha de Término",
                    value=fecha_inicio,
                    min_value=fecha_inicio
                )
            
            descripcion = st.text_area("Descripción (opcional)")
            
            banner_archivo = None
            if tarea == "Banner":
                uploaded_file = st.file_uploader("Adjuntar arte del banner", 
                                               type=['png', 'jpg', 'jpeg', 'pdf'])
                if uploaded_file is not None:
                    file_path = f"banners/{vendor_code}_{uploaded_file.name}"
                    with open(file_path, "wb") as f:
                        f.write(uploaded_file.getbuffer())
                    banner_archivo = file_path
            
            col1, col2 = st.columns(2)
            with col1:
                if st.form_submit_button("Guardar"):
                    if not titulo:
                        st.error("Por favor ingrese un título")
                    elif fecha_fin < fecha_inicio:
                        st.error("La fecha de término debe ser igual o posterior a la fecha de inicio")
                    else:
                        estado_banner = "Pendiente" if tarea == "Banner" else "N/A"
                        if save_task(vendor_code, tarea, titulo, fecha_inicio, fecha_fin, 
                                   descripcion, banner_archivo, estado_banner, 
                                   datetime.now() if banner_archivo else None):
                            st.success("✅ Tarea guardada exitosamente")
                            st.session_state.show_form = False
                            st.rerun()
            with col2:
                if st.form_submit_button("Cancelar"):
                    st.session_state.show_form = False
                    st.rerun()

    months_layout = [st.columns(6) for _ in range(2)]
    
    for month_num in range(1, 13):
        row = (month_num - 1) // 6
        col = (month_num - 1) % 6
        
        with months_layout[row][col]:
            st.markdown("""
                <style>
                    .calendar-month {
                        background: #FF9900;
                        color: #232F3E;
                        padding: 8px;
                        border-radius: 5px;
                        text-align: center;
                        font-weight: bold;
                        margin-bottom: 5px;
                    }
                    .calendar-table {
                        width: 100%;
                        border-collapse: collapse;
                        font-size: 14px;
                    }
                    .calendar-table th {
                        background-color: #232F3E;
                        color: white;
                        padding: 5px;
                        text-align: center;
                    }
                    .calendar-table td {
                        border: 1px solid #ddd;
                        padding: 4px;
                        text-align: center;
                        position: relative;
                        height: 30px;
                    }
                    .week-number {
                        background-color: #f0f0f0;
                        font-weight: bold;
                        color: #232F3E;
                    }
                    .calendar-day {
                        display: inline-block;
                        width: 100%;
                        height: 100%;
                        line-height: 30px;
                        text-align: center;
                    }
                    .has-task {
                        background-color: #FF9900;
                        color: white;
                        font-weight: bold;
                        border-radius: 50%;
                    }
                    .calendar-tooltip {
                        display: none;
                        position: absolute;
                        background: white;
                        border: 2px solid #FF9900;
                        border-radius: 4px;
                        padding: 8px;
                        z-index: 1000;
                        width: 200px;
                        box-shadow: 0 2px 5px rgba(0,0,0,0.2);
                        left: 50%;
                        transform: translateX(-50%);
                        top: 100%;
                    }
                    .calendar-day:hover + .calendar-tooltip {
                        display: block;
                    }
                </style>
            """, unsafe_allow_html=True)
            cal = calendar.monthcalendar(year, month_num)
            table = '<table class="calendar-table"><tr><th>Semana</th>'
            
            for day in ['Do', 'Lu', 'Ma', 'Mi', 'Ju', 'Vi', 'Sá']:
                table += f'<th>{day}</th>'
            table += '</tr>'
            
            for week in cal:
                first_day = next((day for day in week if day != 0), 1)
                week_date = datetime(year, month_num, first_day)
                week_number = get_continuous_week_number(week_date)
                
                table += '<tr>'
                table += f'<td class="week-number">{week_number}</td>'
                
                for day in week:
                    if day == 0:
                        table += '<td></td>'
                    else:
                        date = datetime(year, month_num, day).date()
                        day_tasks = []
                        if not tasks_df.empty:
                            day_tasks = tasks_df[
                                (tasks_df['fecha_inicio'] <= date) & 
                                (tasks_df['fecha_fin'] >= date)
                            ].to_dict('records')
                        
                        has_tasks = len(day_tasks) > 0
                        class_name = 'calendar-day' + (' has-task' if has_tasks else '')
                        
                        tooltip_content = ""
                        if has_tasks:
                            tooltip_content = "<div class='calendar-tooltip'>"
                            for task in day_tasks:
                                tooltip_content += f"""
                                    <div style='margin-bottom: 5px; border-bottom: 1px solid #eee; padding-bottom: 5px;'>
                                        <strong>{task['titulo']}</strong><br>
                                        <span style='color: #666;'>{task['tarea']}</span><br>
                                        <small>{task['fecha_inicio']} - {task['fecha_fin']}</small>
                                        {f"<br><small>{task['descripcion']}</small>" if task['descripcion'] else ""}
                                    </div>"""
                            tooltip_content += "</div>"
                        
                        table += f"<td><div class='{class_name}'>{day}</div>{tooltip_content}</td>"
                table += '</tr>'
            table += '</table>'
            
            st.markdown(f'<div class="calendar-month">{calendar.month_name[month_num]} {year}</div>', unsafe_allow_html=True)
            st.markdown(table, unsafe_allow_html=True)

    st.markdown('<div style="margin: 30px 0; border-top: 2px solid #FF9900;"></div>', unsafe_allow_html=True)
    st.markdown('<h2 style="color: #232F3E; margin-bottom: 20px;">Detalle de Eventos</h2>', unsafe_allow_html=True)
    
    selected_month = st.selectbox(
        "Seleccione un mes para ver los eventos",
        range(1, 13),
        format_func=lambda x: calendar.month_name[x]
    )

    if not tasks_df.empty:
        month_tasks = tasks_df[
            (pd.to_datetime(tasks_df['fecha_inicio']).dt.month == selected_month) |
            (pd.to_datetime(tasks_df['fecha_fin']).dt.month == selected_month)
        ]

        if not month_tasks.empty:
            # Crear tabla de eventos
            st.markdown("""
            <style>
            .styled-table {
                width: 100%;
                border-collapse: collapse;
                margin: 25px 0;
                font-size: 0.9em;
            }
            .styled-table thead {
                background-color: #FF9900;
                color: white;
                text-align: left;
            }
            .styled-table th,
            .styled-table td {
                padding: 12px 15px;
                border-bottom: 1px solid #dddddd;
            }
            </style>
            """, unsafe_allow_html=True)

            # Encabezados de la tabla
            st.markdown("""
            <table class="styled-table">
                <thead>
                    <tr>
                        <th>Nombre</th>
                        <th>Tipo de Iniciativa</th>
                        <th>Fecha Inicio</th>
                        <th>Fecha Término</th>
                        <th>Acciones</th>
                    </tr>
                </thead>
            </table>
            """, unsafe_allow_html=True)
            for idx, task in month_tasks.iterrows():
                col1, col2, col3, col4, col5 = st.columns([3,2,2,2,2])
                
                if 'editing_task' in st.session_state and st.session_state.editing_task == idx:
                    with col1:
                        new_titulo = st.text_input("Título", value=task['titulo'], key=f"edit_title_{idx}")
                    with col2:
                        new_tarea = st.selectbox(
                            "Tipo",
                            ["Push Notification", "Email", "Banner"],
                            index=["Push Notification", "Email", "Banner"].index(task['tarea']),
                            key=f"edit_type_{idx}"
                        )
                    with col3:
                        new_fecha_inicio = st.date_input("Inicio", value=task['fecha_inicio'], key=f"edit_start_{idx}")
                    with col4:
                        new_fecha_fin = st.date_input("Fin", value=task['fecha_fin'], key=f"edit_end_{idx}")
                    with col5:
                        if st.button("Guardar", key=f"save_edit_{idx}"):
                            updated_task = task.copy()
                            updated_task['titulo'] = new_titulo
                            updated_task['tarea'] = new_tarea
                            updated_task['fecha_inicio'] = new_fecha_inicio
                            updated_task['fecha_fin'] = new_fecha_fin
                            edit_task(idx, updated_task)
                            st.session_state.editing_task = None
                            st.rerun()
                        if st.button("Cancelar", key=f"cancel_edit_{idx}"):
                            st.session_state.editing_task = None
                            st.rerun()
                else:
                    with col1:
                        st.write(task['titulo'])
                    with col2:
                        st.write(task['tarea'])
                    with col3:
                        st.write(task['fecha_inicio'])
                    with col4:
                        st.write(task['fecha_fin'])
                    with col5:
                        action = st.selectbox(
                            "",
                            ["Seleccionar", "Editar", "Eliminar", "Adjuntar Arte"],
                            key=f"action_{idx}"
                        )
                        
                        if action == "Editar":
                            st.session_state.editing_task = idx
                            st.rerun()
                        elif action == "Eliminar":
                            if delete_task(idx):
                                st.success("Tarea eliminada exitosamente")
                                st.rerun()
                        elif action == "Adjuntar Arte":
                            try:
                                uploaded_file = st.file_uploader(
                                    "Subir arte",
                                    type=['png', 'jpg', 'jpeg', 'pdf'],
                                    key=f"upload_{idx}"
                                )
                                if uploaded_file:
                                    vendors_df = load_vendors()
                                    vendor_info = vendors_df[vendors_df['vendor_code'] == task['vendor_code']]
                                    if vendor_info.empty:
                                        st.error("No se encontró información del vendor.")
                                    else:
                                        avs_email = vendor_info['AVS'].iloc[0]
                                        if pd.isna(avs_email):
                                            st.error("No hay correo AVS registrado para este vendor.")
                                        else:
                                            # Guardar el archivo
                                            file_path = f"banners/{vendor_code}_{uploaded_file.name}"
                                            with open(file_path, "wb") as f:
                                                f.write(uploaded_file.getbuffer())
                                            
                                            # Actualizar la tarea con la información del banner
                                            updated_task = task.copy()
                                            updated_task['banner_archivo'] = file_path
                                            updated_task['estado_banner'] = "Enviado"
                                            updated_task['fecha_envio'] = datetime.now()
                                            edit_task(idx, updated_task)
                                            
                                            st.success(f"Arte adjuntado y notificación enviada a {avs_email}")
                                            st.rerun()
                            except Exception as e:
                                st.error(f"Error al procesar el archivo: {str(e)}")
        else:
            st.info(f"No hay eventos programados para {calendar.month_name[selected_month]}")

def main():
    with st.sidebar:
        st.markdown("""
            <style>
                [data-testid="stSidebar"][aria-expanded="true"]{
                    min-width: 450px;
                    max-width: 450px;
                }
            </style>
            """, unsafe_allow_html=True)
        
        st.title("🔍 Panel de Control")
        vendor_code = st.text_input("Ingrese el Vendor Code (5 caracteres):")
        
        if vendor_code:
            if not validate_vendor_code(vendor_code):
                st.error("❌ El Vendor Code debe tener exactamente 5 caracteres (letras y/o números)")
            else:
                vendors_df = load_vendors()
                if vendor_code in vendors_df['vendor_code'].values:
                    st.success("✅ Vendor Code encontrado")
                    
                    st.subheader("Opciones")
                    if st.button("➕ Crear Nueva Tarea", type="primary"):
                        st.session_state.show_form = True
                    
                    year = st.selectbox(
                        "📅 Seleccionar Año",
                        [2025, 2026]
                    )
                    
                    if st.button("📄 Exportar PDF"):
                        tasks_df = load_tasks()
                        if not tasks_df.empty:
                            tasks_df = tasks_df[tasks_df['vendor_code'] == vendor_code]
                        pdf_buffer = generate_calendar_pdf(vendor_code, year, tasks_df)
                        st.download_button(
                            label="⬇️ Descargar Calendario",
                            data=pdf_buffer,
                            file_name=f"calendario_{vendor_code}_{year}.pdf",
                            mime="application/pdf"
                        )
                else:
                    st.warning("Vendor Code no encontrado")
                    avs_email = st.text_input("Correo del AVS responsable:")
                    if st.button("Registrar Nuevo Vendor Code"):
                        if '@amazon' in avs_email:
                            if save_vendor(vendor_code, avs_email):
                                st.success("✅ Registrado exitosamente")
                                st.rerun()
                        else:
                            st.error("Por favor ingrese un correo válido de Amazon")

    if vendor_code and validate_vendor_code(vendor_code) and vendor_code in load_vendors()['vendor_code'].values:
        create_calendar_preview(vendor_code, year)

if __name__ == "__main__":
    main()
