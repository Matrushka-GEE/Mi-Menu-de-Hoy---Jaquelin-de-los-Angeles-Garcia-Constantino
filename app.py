import streamlit as st
from io import BytesIO
from pathlib import Path
from openpyxl import load_workbook
from datetime import time, datetime
from urllib.parse import urlparse
from zipfile import BadZipFile

DIAS = [
    'Lunes', 'Martes', 'Miércoles', 'Jueves',
    'Viernes', 'Sábado', 'Domingo'
]

CAMPOS_PLAN = [
    'dia', 'hora_inicio', 'hora_fin',
    'tiempo_comida', 'menu', 'receta_id'
]

CAMPOS_RECETAS = [
    'receta_id', 'nombre', 'ingredientes_cantidades',
    'preparacion', 'video_url', 'estado',
    'fuente_preparacion'
]

BASE = Path(__file__).resolve().parent


def texto(valor):
    return '' if valor is None else str(valor).strip()


def leer_hoja(libro, nombre, campos):
    if nombre not in libro.sheetnames:
        raise ValueError(f'Falta la hoja {nombre}')
    filas = list(libro[nombre].iter_rows(values_only=True))
    if not filas:
        raise ValueError(f'La hoja {nombre} está vacía')
    encabezado = [texto(celda) for celda in filas[0]]
    if any(encabezado.count(campo) != 1 for campo in campos):
        raise ValueError(
            f'Revisa los encabezados de la hoja {nombre}: '
            f'{", ".join(campos)}.'
        )
    registros = []
    for numero, fila in enumerate(filas[1:], start=2):
        if not any(texto(celda) for celda in fila):
            continue
        if any(
            isinstance(celda, str) and celda.startswith('=')
            for celda in fila
        ):
            raise ValueError(
                f'{nombre}, fila {numero}: usa valores, no fórmulas.'
            )
        registro = {
            campo: fila[encabezado.index(campo)]
            for campo in campos
        }
        registros.append(registro)
    if not registros:
        raise ValueError(f'La hoja {nombre} no tiene registros.')
    return registros


def cargar_plan(contenido):
    libro = load_workbook(
        BytesIO(contenido),
        read_only=True,
        data_only=False
    )
    try:
        plan = leer_hoja(libro, 'Plan', CAMPOS_PLAN)
        filas_recetas = leer_hoja(
            libro, 'Recetas', CAMPOS_RECETAS
        )
    finally:
        libro.close()
    recetas = {}
    for fila in filas_recetas:
        receta = {
            campo: texto(valor)
            for campo, valor in fila.items()
        }
        clave = receta['receta_id']
        if not clave or clave in recetas:
            raise ValueError(
                f'Identificador de receta vacío o repetido: {clave!r}'
            )
        if not receta['nombre'] or not receta['ingredientes_cantidades']:
            raise ValueError(
                f'{clave!r}: faltan nombre o ingredientes y cantidades.'
            )
        if receta['video_url'] and not enlace_valido(
            receta['video_url']
        ):
            raise ValueError(
                f'{clave!r}: video_url debe ser un enlace HTTPS válido.'
            )
        recetas[clave] = receta
    validar_plan(plan, recetas)
    return plan, recetas


def minutos(valor):
    if isinstance(valor, time):
        return valor.hour * 60 + valor.minute
    cadena = texto(valor)
    partes = cadena.split(':')
    if (
        len(partes) != 2
        or len(cadena) != 5
        or not all(p.isdigit() for p in partes)
    ):
        raise ValueError(
            f'Hora inválida: {cadena!r}. '
            'Usa HH:MM, por ejemplo 14:00.'
        )
    horas, mins = int(partes[0]), int(partes[1])
    if not 0 <= horas <= 23 or not 0 <= mins <= 59:
        raise ValueError(
            f'La hora {cadena!r} está fuera de formato.'
        )
    return horas * 60 + mins


def hora_visible(valor):
    total = minutos(valor)
    return f'{total // 60:02d}:{total % 60:02d}'


def enlace_valido(url):
    partes = urlparse(texto(url))
    return partes.scheme == 'https' and bool(partes.netloc)


def validar_plan(plan, recetas):
    claves = set()
    for numero, fila in enumerate(plan, start=2):
        for campo in [
            'dia', 'tiempo_comida', 'menu', 'receta_id'
        ]:
            fila[campo] = texto(fila[campo])
            if not fila[campo]:
                raise ValueError(
                    f'Plan, fila {numero}: falta el valor {campo}.'
                )
        if fila['dia'] not in DIAS:
            raise ValueError(
                f'Plan, fila {numero}: día inválido {fila["dia"]!r}.'
            )
        inicio = minutos(fila['hora_inicio'])
        fin = minutos(fila['hora_fin'])
        if fin < inicio:
            raise ValueError(
                f'Plan, fila {numero}: la hora de fin no puede ser '
                'anterior a la hora de inicio. '
                'No se admiten intervalos nocturnos.'
            )
        fila['inicio'] = inicio
        fila['fin'] = fin
        if fila['receta_id'] not in recetas:
            raise ValueError(
                f'Plan, fila {numero}: receta_id '
                f'{fila["receta_id"]!r} no existe en Recetas.'
            )
        clave = (
            fila['dia'],
            inicio,
            fila['tiempo_comida'],
            fila['menu']
        )
        if clave in claves:
            raise ValueError(
                f'Horario duplicado: {fila["dia"]}, '
                f'{fila["tiempo_comida"]}, {fila["menu"]}.'
            )
        claves.add(clave)


def consultar_dia(plan, dia):
    filas = [
        fila for fila in plan
        if texto(fila['dia']) == dia
    ]
    return sorted(filas, key=lambda fila: fila['inicio'])


def estado_horario(fila, minuto):
    if minuto < fila['inicio']:
        return 'Próximo'
    if minuto <= fila['fin']:
        return 'En Horario'
    return 'Horario Transcurrido'


def mostrar_menu(fila, recetas, minuto):
    receta = recetas[fila['receta_id']]
    inicio_txt = hora_visible(fila['hora_inicio'])
    fin_txt = hora_visible(fila['hora_fin'])
    horario = inicio_txt if inicio_txt == fin_txt else f'{inicio_txt} - {fin_txt}'
    with st.container(border=True):
        st.caption(f"{horario} - {fila['tiempo_comida']} - {estado_horario(fila, minuto)}")
        st.subheader(fila['menu'])
        st.write(receta['ingredientes_cantidades'])
        if receta['preparacion']:
            st.write(receta['preparacion'])
        else:
            st.caption(f"Estado de preparación: {receta['estado']}")
        if receta['video_url']:
            st.link_button('Ver video de preparación', receta['video_url'])
        with st.expander('Preparación y Tutorial'):
            completa = all(receta[c] for c in ['preparacion', 'video_url', 'fuente_preparacion'])
            if receta['estado'] == 'Revisada' and completa:
                # CORREGIDO: 'preparacion' en minúsculas
                st.text(receta['preparacion'])
                st.link_button('Abrir tutorial de cocina', receta['video_url'])
                st.caption("Fuente de preparación: " + receta['fuente_preparacion'])
            else:
                st.info("Preparación y video pendientes de revisión. No se puede mostrar el contenido completo.")


def main():
    st.set_page_config(
        page_title='Mi Menú de Hoy - Jaquelin Constantino',
        page_icon='🍽️',
        layout='centered'
    )
    st.title('Mi menú de hoy - Jaquelin Constantino')
    st.write('Consulta los horarios, alimentos y cantidades de tu documento.')
    # CORREGIDO: 'xlsx' en minúsculas
    archivo = st.file_uploader('Cargar mi Excel', type=['xlsx'], accept_multiple_files=False)
    try:
        # CORREGIDO: paréntesis añadidos a archivo.getvalue()
        contenido = archivo.getvalue() if archivo else (BASE / 'Mi_menu_de_hoy.xlsx').read_bytes()
        plan, recetas = cargar_plan(contenido)
    except (ValueError, KeyError, OSError, BadZipFile) as error:
        st.error(f'No pude cargar el plan: {error}')
        st.stop()

    st.caption('Archivo cargado: ' + (archivo.name if archivo else 'Mi_menu_de_hoy.xlsx'))

    modo = st.radio(
        'Modo de visualización',
        ['Días de la semana', 'Día del ciclo de 15 días'],
        horizontal=True
    )
    if modo == 'Días de la semana':
        dia = st.selectbox('Día', DIAS)
    else:
        numero = st.number_input('Día del ciclo', min_value=1, max_value=15, step=1)
        dia = DIAS[(numero - 1) % 7]
        st.caption(f'Día {numero}: {dia} (el ciclo documentado comienza en lunes)')
    ahora = datetime.now()
    hora = st.time_input('Hora actual', value=ahora.strftime('%H:%M'), step=60)
    #hora = st.time_input('Hora actual', value=time(12, 0), step=60)
    st.caption('La hora consultada es manual para probar la agenda; no es un reloj ni envía avisos.')
    minuto = hora.hour * 60 + hora.minute

    filas = consultar_dia(plan, dia)
    solo_actual = st.checkbox('Mostrar solo lo que corresponde a esta hora')
    actuales = [fila for fila in filas if estado_horario(fila, minuto) == 'En Horario']

    if not filas:
        st.warning('No hay registros para el día seleccionado.')
    elif solo_actual:
        if actuales:
            for fila in actuales:
                mostrar_menu(fila, recetas, minuto)
        else:
            siguientes = [fila for fila in filas if fila['inicio'] > minuto]
            if siguientes:
                siguiente = siguientes[0]
                st.info(
                    f"Fuera de los horarios indicados. Siguiente: {siguiente['tiempo_comida']} "
                    f"a las {hora_visible(siguiente['hora_inicio'])}."
                )
            else:
                st.info('Todos los horarios del día seleccionado han transcurrido.')
    else:
        if not actuales:
            siguientes = [fila for fila in filas if fila['inicio'] > minuto]
            if siguientes:
                siguiente = siguientes[0]
                st.info(
                    f"Fuera de los horarios indicados. Siguiente: {siguiente['tiempo_comida']} "
                    f"a las {hora_visible(siguiente['hora_inicio'])}."
                )
        for fila in filas:
            mostrar_menu(fila, recetas, minuto)
    with st.expander('Sobre este plan'):
        st.write('Distribución tomada de horario semanal')


if __name__ == '__main__':
    main()
