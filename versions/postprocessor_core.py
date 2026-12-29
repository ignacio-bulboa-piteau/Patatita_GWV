from pathlib import Path
from datetime import datetime
import math
import re
import string
import logging
import zipfile
from xml.sax.saxutils import escape as xml_escape

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.chart import ScatterChart, Reference
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.drawing.line import LineProperties
from openpyxl.utils.datetime import to_excel

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger(__name__)

SINGLE_OBS_COLOR = "FF8A00"
SINGLE_SIM_COLOR = "3D85C6"
SINGLE_SENSOR_COLOR = "FF8A00"

MULTI_SENSOR_COLORS = [
    "00008B",
    "FF8A00",
    "7CFC00",
    "FFDB58",
    "87CEEB",
    "90EE90",
    "D3D3D3",
    "006400",
    "FF6961",
    "8B0000",
]


def ensure_parent_dir(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)


def validate_file_exists(path: Path, label: str):
    if not path.exists():
        raise FileNotFoundError(f"No existe {label}: {path}")


def validate_piezo_columns(df: pd.DataFrame):
    required = {"Name", "Piezo_name", "Sensor_elevation", "Zone"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Faltan columnas en piezo info: {missing}")


def generate_piezo_info_from_target(target_path: Path, output_path: Path) -> pd.DataFrame:
    """Genera un piezo info file a partir únicamente del target file.

    Name y Piezo_name se fijan al nombre del sensor, Sensor_elevation es el
    promedio de los valores Computed/Simulated (SIM) de ese sensor, y Zone
    se fija como "No_Zone".
    """
    validate_file_exists(target_path, "target file")

    list_pobs, _, pob_dict_sim, _ = parse_target_file(target_path)
    if not list_pobs:
        raise ValueError("No se encontraron sensores en el target file.")

    rows = []
    for sensor in list_pobs:
        sim_values = pob_dict_sim.get(sensor, (None, []))[1]
        elevation = float(np.mean(sim_values)) if sim_values else np.nan
        rows.append(
            {
                "Name": sensor,
                "Piezo_name": sensor,
                "Sensor_elevation": elevation,
                "Zone": "No_Zone",
            }
        )

    piezo_info = pd.DataFrame(rows, columns=["Name", "Piezo_name", "Sensor_elevation", "Zone"])
    ensure_parent_dir(output_path)
    piezo_info.to_excel(output_path, index=False)
    return piezo_info


def create_piezo_info_from_target(target_path: Path) -> pd.DataFrame:
    list_pobs = []
    with target_path.open("r", encoding="utf-8") as target_file:
        for line in target_file:
            if len(line.split(",")) == 1:
                sensor = line.strip()
                if sensor:
                    list_pobs.append(sensor)

    list_pobs = sorted(set(list_pobs))
    piezo_info = pd.DataFrame(list_pobs, columns=["Piezo_name"])
    piezo_info["Name"] = piezo_info["Piezo_name"]
    piezo_info["Sensor_elevation"] = np.nan
    piezo_info["Zone"] = "No_Zone"
    piezo_info.to_excel("piezo_info_file.xlsx", index=False)
    return piezo_info


def load_piezo_info(config) -> pd.DataFrame:
    if config["use_piezo_info_file"]:
        validate_file_exists(config["piezo_info_path"], "piezo info file")

        piezo_info = pd.read_excel(config["piezo_info_path"])
        validate_piezo_columns(piezo_info)

        piezo_info = piezo_info.copy()
        piezo_info.drop_duplicates(subset="Name", inplace=True)
        piezo_info["Name"] = piezo_info["Name"].astype(str).str.strip()
        piezo_info["Piezo_name"] = piezo_info["Piezo_name"].astype(str).str.strip()
        piezo_info["Zone"] = piezo_info["Zone"].astype(str).str.strip()

        piezo_info.sort_values(by=["Piezo_name", "Sensor_elevation"], ascending=[True, False], inplace=True)
        piezo_info.reset_index(drop=True, inplace=True)
        return piezo_info

    config["plot_sensor_elevation"] = False
    config["split_zones"] = False
    return create_piezo_info_from_target(config["target_path"])


def parse_target_file(target_path: Path):
    list_pobs = []
    pob_dict_obs = {}
    pob_dict_sim = {}

    i = 0
    b = 0
    n_obs = 0
    n_sim = 0
    time_obs = []
    time_sim = []
    head_obs = []
    head_sim = []
    max_value = -1

    with target_path.open("r", encoding="utf-8") as target_file:
        for line in target_file:
            parts = line.split(",")

            if len(parts) == 1:
                sensor = line.strip()
                if sensor:
                    list_pobs.append(sensor)

            elif len(parts) == 2 and "Observed" in parts[1]:
                n_obs = int(parts[0])
                b = 0
                time_obs = []
                head_obs = []
                max_value = max(max_value, n_obs)

            elif b < n_obs:
                time_obs.append(int(line.split(",")[0].split(".")[0]))
                head_obs.append(float(parts[1]))
                b += 1

            elif len(parts) == 2 and "Computed" in parts[1]:
                n_sim = int(line.split(",")[0].split(".")[0])
                i = 0
                time_sim = []
                head_sim = []
                max_value = max(max_value, n_sim)

            elif i <= n_sim:
                time_sim.append(int(line.split(",")[0].split(".")[0]))
                head_sim.append(float(parts[1]))
                i += 1
                if i == n_sim and list_pobs:
                    key = list_pobs[-1]
                    pob_dict_obs[key] = (time_obs, head_obs)
                    pob_dict_sim[key] = (time_sim, head_sim)

    list_pobs = sorted(set([p.strip() for p in list_pobs if p.strip()]))
    return list_pobs, pob_dict_obs, pob_dict_sim, max_value


def validate_sensors(list_info_pobs, list_pobs):
    missing = [item for item in list_info_pobs if item not in list_pobs]
    if missing:
        raise SystemExit(
            "Los siguientes sensores del info file no están en el target file:\n"
            + "\n".join(missing)
        )


def build_sensor_dict(piezo_info, list_pobs):
    sensor_dict = {}
    for sensor in list_pobs:
        matches = piezo_info["Sensor_elevation"][piezo_info["Name"] == sensor].values
        sensor_dict[sensor] = matches[0] if len(matches) > 0 else np.nan
    return sensor_dict


def build_final_df(piezo_info, pob_dict_obs, pob_dict_sim, sensor_dict, initial_date):
    initial_date = initial_date - pd.Timedelta(days=1)
    max_value = max(
        max(len(v[0]) for v in pob_dict_obs.values()) if pob_dict_obs else 0,
        max(len(v[0]) for v in pob_dict_sim.values()) if pob_dict_sim else 0,
    )

    final_df = pd.DataFrame(index=range(max_value))

    for pob in piezo_info["Name"]:
        try:
            temp_sim_df = pd.DataFrame()
            temp_obs_df = pd.DataFrame()

            sim_date = pob_dict_sim[pob][0]
            temp_sim_df[f"Date_{pob}_SIM"] = initial_date + pd.to_timedelta(sim_date, unit="D")
            temp_sim_df[f"{pob}_SIM"] = pob_dict_sim[pob][1]
            temp_sim_df[f"{pob}_Sensor"] = sensor_dict[pob]

            obs_date = pob_dict_obs[pob][0]
            temp_obs_df[f"Date_{pob}_OBS"] = initial_date + pd.to_timedelta(obs_date, unit="D")
            temp_obs_df[f"{pob}_OBS"] = pob_dict_obs[pob][1]

            final_df = pd.concat([final_df, temp_obs_df, temp_sim_df], axis=1)

        except KeyError as e:
            raise KeyError(f"Sensor '{e.args[0]}' is missing in the target data file")

    return final_df


def export_update_file(final_df, update_path):
    ensure_parent_dir(update_path)
    workbook = openpyxl.Workbook()
    sheet = workbook.active

    data = final_df.copy()
    list_of_lists = data.values.tolist()
    list_of_lists.insert(0, list(data.columns))

    for line in list_of_lists:
        sheet.append(line)

    workbook.save(update_path)


def update_chart_data(chart_path: Path, update_data_path: Path, output_path: Path, log_callback=print):
    """Actualiza la hoja "Data" de un chart file existente con los datos de un
    update output file, conservando los gráficos, y guarda el resultado en un
    nuevo archivo.

    Para que esto sea rápido incluso con muchos gráficos, no se usa un
    round-trip completo de openpyxl (que reconstruye todos los gráficos del
    libro). En su lugar se reescribe únicamente el XML interno de la hoja
    "Data" dentro del .xlsx, dejando el resto de las hojas/gráficos
    completamente intactos.
    """
    validate_file_exists(chart_path, "chart file a actualizar")
    validate_file_exists(update_data_path, "update output file")

    if Path(chart_path).resolve() == Path(output_path).resolve():
        raise ValueError("El chart file actualizado debe ser un archivo distinto al chart file a actualizar.")

    log_callback("Leyendo update output file...\n")
    update_workbook = openpyxl.load_workbook(update_data_path, read_only=True, data_only=True)
    try:
        update_sheet = update_workbook.active
        rows = [list(row) for row in update_sheet.iter_rows(values_only=True)]
    finally:
        update_workbook.close()

    if not rows:
        raise ValueError("El update output file no contiene datos.")

    log_callback("Actualizando la hoja 'Data' del chart file...\n")
    ensure_parent_dir(output_path)
    _overwrite_data_sheet_in_xlsx(chart_path, output_path, rows)

    log_callback(
        "Datos pegados en la hoja 'Data'. Si el número de filas cambió, revisa que los "
        "gráficos sigan cubriendo todo el rango de datos.\n"
    )
    log_callback(f"Chart file actualizado generado: {output_path}\n")


def _column_letters(col: int) -> str:
    letters = ""
    while col > 0:
        col, remainder = divmod(col - 1, 26)
        letters = string.ascii_uppercase[remainder] + letters
    return letters


def _find_attr(tag: str, attr: str):
    match = re.search(rf'{attr}="([^"]*)"', tag)
    return match.group(1) if match else None


def _locate_data_sheet_part(workbook_xml: str, rels_xml: str) -> str:
    data_tag = None
    for tag in re.findall(r"<sheet\b[^>]*/>", workbook_xml):
        if _find_attr(tag, "name") == "Data":
            data_tag = tag
            break
    if data_tag is None:
        raise ValueError('El chart file a actualizar no contiene una hoja "Data".')

    rid = _find_attr(data_tag, "r:id")
    if not rid:
        raise ValueError('No se pudo resolver la relación de la hoja "Data".')

    target = None
    for tag in re.findall(r"<Relationship\b[^>]*/>", rels_xml):
        if _find_attr(tag, "Id") == rid:
            target = _find_attr(tag, "Target")
            break
    if not target:
        raise ValueError('No se pudo resolver el archivo interno de la hoja "Data".')

    target = target.lstrip("/")
    return target if target.startswith("xl/") else f"xl/{target}"


def _ensure_date_style(styles_xml: str):
    """Asegura que exista una entrada cellXfs con formato de fecha (numFmtId
    incorporado 14, sin horas) en styles.xml, reutilizándola si ya existe.
    Devuelve (styles_xml posiblemente modificado, índice de estilo).
    """
    match = re.search(r"<cellXfs\b[^>]*>.*?</cellXfs>", styles_xml, re.DOTALL)
    if not match:
        raise ValueError("No se encontró cellXfs en styles.xml del chart file.")

    block = match.group(0)
    xf_tags = re.findall(r"<xf\b.*?(?:/>|</xf>)", block, re.DOTALL)
    for idx, tag in enumerate(xf_tags):
        if _find_attr(tag, "numFmtId") == "14":
            return styles_xml, idx

    count_match = re.search(r'<cellXfs count="(\d+)"', block)
    if not count_match:
        raise ValueError("No se pudo leer el conteo de cellXfs en styles.xml.")
    old_count = int(count_match.group(1))

    new_xf = '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    new_block = block.replace(f'count="{old_count}"', f'count="{old_count + 1}"', 1)
    new_block = new_block.replace("</cellXfs>", new_xf + "</cellXfs>", 1)

    new_styles_xml = styles_xml[: match.start()] + new_block + styles_xml[match.end():]
    return new_styles_xml, old_count


def _build_cell_xml(ref: str, value, date_style_index: int) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, datetime):
        serial = to_excel(value)
        return f'<c r="{ref}" s="{date_style_index}"><v>{serial}</v></c>'
    if isinstance(value, (int, float, np.integer, np.floating)):
        return f'<c r="{ref}"><v>{value}</v></c>'
    text = xml_escape(str(value))
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def _build_sheet_data_xml(rows, date_style_index: int):
    row_fragments = []
    for r_idx, row in enumerate(rows, start=1):
        cells = "".join(
            _build_cell_xml(f"{_column_letters(c_idx)}{r_idx}", value, date_style_index)
            for c_idx, value in enumerate(row, start=1)
        )
        row_fragments.append(f'<row r="{r_idx}">{cells}</row>')

    n_cols = len(rows[0]) if rows else 0
    last_col = _column_letters(n_cols) if n_cols else "A"
    dimension_ref = f"A1:{last_col}{len(rows)}" if rows else "A1"
    return "<sheetData>" + "".join(row_fragments) + "</sheetData>", dimension_ref


def _overwrite_data_sheet_in_xlsx(chart_path: Path, output_path: Path, rows):
    with zipfile.ZipFile(chart_path, "r") as src_zip:
        names = set(src_zip.namelist())
        required = {"xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml"}
        if not required.issubset(names):
            raise ValueError("El chart file a actualizar no tiene un formato .xlsx válido.")

        workbook_xml = src_zip.read("xl/workbook.xml").decode("utf-8")
        rels_xml = src_zip.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        data_sheet_part = _locate_data_sheet_part(workbook_xml, rels_xml)

        if data_sheet_part not in names:
            raise ValueError('El chart file a actualizar no contiene una hoja "Data".')

        sheet_xml = src_zip.read(data_sheet_part).decode("utf-8")
        styles_xml = src_zip.read("xl/styles.xml").decode("utf-8")

        styles_xml, date_style_index = _ensure_date_style(styles_xml)
        sheet_data_xml, dimension_ref = _build_sheet_data_xml(rows, date_style_index)

        sheet_xml = re.sub(
            r"<sheetData\s*/>|<sheetData>.*?</sheetData>",
            lambda _match: sheet_data_xml,
            sheet_xml,
            count=1,
            flags=re.DOTALL,
        )
        sheet_xml = re.sub(
            r'<dimension ref="[^"]*"\s*/>',
            lambda _match: f'<dimension ref="{dimension_ref}"/>',
            sheet_xml,
            count=1,
        )

        tmp_output_path = output_path.with_name(output_path.name + ".tmp")
        with zipfile.ZipFile(tmp_output_path, "w", zipfile.ZIP_DEFLATED) as dest_zip:
            for item in src_zip.infolist():
                if item.filename == data_sheet_part:
                    dest_zip.writestr(item, sheet_xml)
                elif item.filename == "xl/styles.xml":
                    dest_zip.writestr(item, styles_xml)
                else:
                    dest_zip.writestr(item, src_zip.read(item.filename))

    tmp_output_path.replace(output_path)


def get_excel_cell(row, col):
    col_letter = string.ascii_uppercase[(col - 1) % 26]
    quotient = (col - 1) // 26
    if quotient > 0:
        col_letter = string.ascii_uppercase[quotient - 1] + col_letter
    return f"{col_letter}{row}"


def line_plot(plots, lines):
    plot_list = []
    if plots > lines:
        n_plots = plots / lines
        if (math.ceil(n_plots) - n_plots) == 0:
            for _ in range(int(lines)):
                plot_list.append(math.ceil(n_plots))
        else:
            for _ in range(int(lines)):
                plot_list.append(math.ceil(n_plots))
            plot_list.append(plots - math.floor(n_plots) * lines)
    else:
        raise ValueError("Number of lines greater than number of plots: ABORT")
    return plot_list


def line_plot_positions(plots, lines):
    positions = []
    plot_list = line_plot(plots, lines)
    row_start = 2
    for line in range(lines):
        col_start = 1
        for _ in range(plot_list[line]):
            positions.append((row_start, col_start))
            col_start += 10
        row_start += 20
    return positions


def line_name_positions(positions):
    return [(position[0] - 1, position[1] + 4) for position in positions]


def get_n_values(data):
    return [len(col.dropna()) for _, col in data.items()]


def get_max_values(data):
    return [col.max() for _, col in data.items()]


def get_min_values(data):
    return [col.min() for _, col in data.items()]


def scale_y_max(num, adjust):
    if num >= 100:
        return (num // 100) * 100 + adjust
    elif num >= 10:
        return (num // 10) * 10 + 10
    return num


def scale_y_min(num, adjust):
    if num >= 100:
        scaled_num = (num // 100) * 100 - adjust
        return scaled_num if scaled_num >= 0 else num
    elif num >= 10:
        scaled_num = (num // 10) * 10 - 10
        return scaled_num if scaled_num >= 0 else num
    return num


def to_multipiezo_dict(df):
    for column in df.columns:
        if column in ["Zone", "Name", "Piezo_name"]:
            df[column] = df[column].astype(str).str.strip()

    sensor_dict = {}
    for piezo in df["Piezo_name"].unique():
        sensor_names = df[df["Piezo_name"] == piezo]["Name"].tolist()
        if len(sensor_names) > 1:
            for sensor in sensor_names:
                sensor_dict[sensor] = sensor_names
    return sensor_dict


def sort_sensors_by_elevation(sensor_list, piezo_info):
    temp = []
    for sensor in sensor_list:
        values = piezo_info.loc[piezo_info["Name"] == sensor, "Sensor_elevation"].values
        elevation = values[0] if len(values) > 0 else np.nan
        temp.append((sensor, elevation))
    temp = sorted(temp, key=lambda x: (np.inf if pd.isna(x[1]) else x[1]))
    return [sensor for sensor, _ in temp]


def zones(df):
    zonas_unicas = df["Zone"].unique()
    valores_por_zona = {}
    zone_position = {}
    for zona in zonas_unicas:
        df_zona = df[df["Zone"] == zona]
        valores_sensor = df_zona["Name"].unique()
        valores_por_zona[zona] = list(valores_sensor)
        zone_position[zona] = 0
    return valores_por_zona, zonas_unicas, zone_position


def style_chart(chart, config, title):
    font = Font(typeface=config["chart_title_font"])
    cp = CharacterProperties(latin=font, sz=config["chart_title_size"], b=config["chart_title_bold"])
    pp = ParagraphProperties(defRPr=cp)
    chart.title = title
    chart.title.tx.rich.p[0].pPr = pp

    chart.x_axis.majorUnit = config["x_mayor_unit"]
    chart.x_axis.scaling.min = config["x_min"]
    chart.x_axis.scaling.max = config["x_max"]
    font_ = Font(typeface=config["x_title_font"])
    cp = CharacterProperties(sz=config["x_title_size"], latin=font_)
    chart.x_axis.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])
    chart.x_axis.txPr.properties.rot = "-2700000"
    chart.x_axis.number_format = config["x_label_format"]
    chart.x_axis.majorTimeUnit = config["x_time_unit"]

    font_ = Font(typeface=config["y_label_font"])
    cp = CharacterProperties(sz=config["y_label_size"], latin=font_)
    chart.y_axis.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])

    chart.y_axis.title = config["y_title"]
    font = Font(typeface=config["y_title_font"])
    cp = CharacterProperties(latin=font, sz=config["y_title_size"], b=config["y_title_bold"])
    pp = ParagraphProperties(defRPr=cp)
    chart.y_axis.title.tx.rich.p[0].pPr = pp

    chart.legend.position = config["legend_pos"]
    font = Font(typeface=config["legend_font"])
    cp = CharacterProperties(latin=font, sz=config["legend_size"], b=config["legend_bold"])
    pp = ParagraphProperties(defRPr=cp)
    chart.legend.textProperties = RichText(p=[Paragraph(pPr=pp, endParaRPr=cp)])

    chart.width = 15
    chart.height = 10

    line_prop = LineProperties(prstDash="dash")
    spPr = openpyxl.chart.shapes.GraphicalProperties(solidFill="FFA94D", ln=line_prop)
    chart.y_axis.majorGridlines = ChartLines(spPr)

    # A partir de openpyxl 3.1.4 el marco de los ejes y del área de trazado
    # dejó de dibujarse por defecto, aunque no se cambie el código. Se fija
    # explícitamente para recuperar el aspecto anterior.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    axis_line = LineProperties(solidFill="000000", w=9525)
    chart.x_axis.spPr = GraphicalProperties(ln=axis_line)
    chart.y_axis.spPr = GraphicalProperties(ln=axis_line)
    chart.plot_area.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="000000", w=9525))

    # Ventana del gráfico con esquinas rectas (sin bordes redondeados).
    chart.roundedCorners = False

    # Margen del área de trazado un poco más amplio para que la leyenda
    # no se superponga con los ejes.
    chart.layout = Layout(
        manualLayout=ManualLayout(
            layoutTarget="inner",
            xMode="edge",
            yMode="edge",
            x=0.12,
            y=0.12,
            w=0.80,
            h=0.62,
        )
    )
    chart.legend.overlay = False


def main_process(config, log_callback=print):
    validate_file_exists(config["target_path"], "target file")

    log_callback("Cargando piezo info...\n")
    piezo_info = load_piezo_info(config)

    log_callback("Procesando target file...\n")
    list_pobs, pob_dict_obs, pob_dict_sim, _ = parse_target_file(config["target_path"])

    list_info_pobs = list(piezo_info["Name"].unique())
    validate_sensors(list_info_pobs, list_pobs)

    sensor_dict = build_sensor_dict(piezo_info, list_info_pobs)
    final_df = build_final_df(piezo_info, pob_dict_obs, pob_dict_sim, sensor_dict, config["initial_date"])

    if config["only_update_file"]:
        log_callback("Generando update file...\n")
        export_update_file(final_df, config["update_path"])
        log_callback(f"Archivo generado: {config['update_path']}\n")
        return

    log_callback("Generando chart workbook...\n")
    data = final_df.copy()
    list_of_lists = data.values.tolist()
    list_of_lists.insert(0, list(data.columns))

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"

    for line in list_of_lists:
        sheet.append(line)

    if not config["split_zones"]:
        chart_sheet = workbook.create_sheet("Chart Sheet")

    n_pobs = int(len(data.columns) / 5)
    n_values = get_n_values(data)
    y_max_values = get_max_values(data)
    y_min_values = get_min_values(data)

    if config["split_zones"]:
        _, zone_values, zone_positions = zones(piezo_info)
        dict_sheets = {zone: workbook.create_sheet(zone) for zone in zone_values}

    multipiezo_dict = to_multipiezo_dict(piezo_info)
    multipiezo_names = list(multipiezo_dict.keys())

    positions = line_plot_positions(max(n_pobs, 1), config["number_of_lines"])
    name_positions = line_name_positions(positions)
    excel_positions = [get_excel_cell(position[0], position[1]) for position in positions]

    plotted_groups = []
    new_pos_idx = 0
    pos_counter = 0

    for pob_idx in range(int(n_pobs)):
        chart = ScatterChart()
        sensor_name = piezo_info["Name"].tolist()[pob_idx]

        if sensor_name in multipiezo_names and sensor_name not in plotted_groups:
            group_sensors = sort_sensors_by_elevation(multipiezo_dict[sensor_name], piezo_info)
            plotted_groups += group_sensors
            new_counter = 0
            final_max_y = []
            final_min_y = []

            for sensor in group_sensors:
                base_col = (pob_idx + new_counter) * 5
                color = MULTI_SENSOR_COLORS[new_counter % len(MULTI_SENSOR_COLORS)]

                x_values = Reference(sheet, min_col=base_col + 1, min_row=2, max_row=n_values[base_col] + 1)
                y_values = Reference(sheet, min_col=base_col + 2, min_row=2, max_row=n_values[base_col + 1] + 1)
                x2_values = Reference(sheet, min_col=base_col + 3, min_row=2, max_row=n_values[base_col + 2] + 1)
                y2_values = Reference(sheet, min_col=base_col + 4, min_row=2, max_row=n_values[base_col + 3] + 1)
                y3_values = Reference(sheet, min_col=base_col + 5, min_row=2, max_row=n_values[base_col + 4] + 1)

                if config["plot_sensor_elevation"] and config["plot_obs"]:
                    min_y = min([y_min_values[base_col + 1], y_min_values[base_col + 3], y_min_values[base_col + 4]])
                    max_y = max([y_max_values[base_col + 1], y_max_values[base_col + 3], y_max_values[base_col + 4]])
                elif (not config["plot_sensor_elevation"]) and config["plot_obs"]:
                    min_y = min([y_min_values[base_col + 1], y_min_values[base_col + 3]])
                    max_y = max([y_max_values[base_col + 1], y_max_values[base_col + 3]])
                elif config["plot_sensor_elevation"] and (not config["plot_obs"]):
                    min_y = min([y_min_values[base_col + 3], y_min_values[base_col + 4]])
                    max_y = max([y_max_values[base_col + 3], y_max_values[base_col + 4]])
                else:
                    min_y = y_min_values[base_col + 3]
                    max_y = y_max_values[base_col + 3]

                final_min_y.append(min_y)
                final_max_y.append(max_y)

                series_obs = openpyxl.chart.Series(y_values, x_values, title=sensor + " OBS")
                series_obs.marker.graphicalProperties.noFill = True
                series_obs.marker.graphicalProperties.line.solidFill = color
                series_obs.graphicalProperties.line.noFill = True
                series_obs.marker.symbol = "circle"
                series_obs.marker.size = 6

                series_sim = openpyxl.chart.Series(y2_values, x2_values, title=sensor + " SIM")
                series_sim.graphicalProperties.line.solidFill = color

                if config["plot_sensor_elevation"]:
                    series_sensor = openpyxl.chart.Series(y3_values, x2_values, title=sensor + " Sensor")
                    series_sensor.graphicalProperties.line.dashStyle = "dash"
                    series_sensor.graphicalProperties.line.width = 1000 / 0.08 * 1.5
                    series_sensor.graphicalProperties.line.solidFill = color

                if config["plot_obs"]:
                    chart.series.append(series_obs)
                chart.series.append(series_sim)
                if config["plot_sensor_elevation"]:
                    chart.series.append(series_sensor)

                new_counter += 1

            title = piezo_info["Piezo_name"][piezo_info["Name"] == sensor_name].values[0]
            style_chart(chart, config, title)

            if config["scale_y_axis"]:
                chart.y_axis.scaling.min = scale_y_min(min(final_min_y), config["scale_y_axis_min_ajust"])
                chart.y_axis.scaling.max = scale_y_max(max(final_max_y), config["scale_y_axis_max_ajust"])

            if config["split_zones"]:
                zone = piezo_info[piezo_info["Name"] == sensor_name]["Zone"].values[0]
                split_sheet = dict_sheets[zone]
                split_counter = zone_positions[zone]
                split_sheet.add_chart(chart, excel_positions[split_counter])
                split_sheet.cell(name_positions[split_counter][0], name_positions[split_counter][1]).value = title
                zone_positions[zone] += 1
            else:
                chart_sheet.add_chart(chart, excel_positions[pos_counter])
                chart_sheet.cell(name_positions[new_pos_idx][0], name_positions[new_pos_idx][1]).value = title
                pos_counter += 1
                new_pos_idx += 1

        elif sensor_name not in multipiezo_names:
            base_col = pob_idx * 5
            final_max_y = []
            final_min_y = []

            x_values = Reference(sheet, min_col=base_col + 1, min_row=2, max_row=n_values[base_col] + 1)
            y_values = Reference(sheet, min_col=base_col + 2, min_row=2, max_row=n_values[base_col + 1] + 1)
            x2_values = Reference(sheet, min_col=base_col + 3, min_row=2, max_row=n_values[base_col + 2] + 1)
            y2_values = Reference(sheet, min_col=base_col + 4, min_row=2, max_row=n_values[base_col + 3] + 1)
            x3_values = x2_values
            y3_values = Reference(sheet, min_col=base_col + 5, min_row=2, max_row=n_values[base_col + 4] + 1)

            if config["plot_sensor_elevation"] and config["plot_obs"]:
                min_y = min([y_min_values[base_col + 1], y_min_values[base_col + 3], y_min_values[base_col + 4]])
                max_y = max([y_max_values[base_col + 1], y_max_values[base_col + 3], y_max_values[base_col + 4]])
            elif (not config["plot_sensor_elevation"]) and config["plot_obs"]:
                min_y = min([y_min_values[base_col + 1], y_min_values[base_col + 3]])
                max_y = max([y_max_values[base_col + 1], y_max_values[base_col + 3]])
            elif config["plot_sensor_elevation"] and (not config["plot_obs"]):
                min_y = min([y_min_values[base_col + 3], y_min_values[base_col + 4]])
                max_y = max([y_max_values[base_col + 3], y_max_values[base_col + 4]])
            else:
                min_y = y_min_values[base_col + 3]
                max_y = y_max_values[base_col + 3]

            final_min_y.append(min_y)
            final_max_y.append(max_y)

            series_obs = openpyxl.chart.Series(y_values, x_values, title=sensor_name + " OBS")
            series_obs.marker.graphicalProperties.noFill = True
            series_obs.marker.graphicalProperties.line.solidFill = SINGLE_OBS_COLOR
            series_obs.graphicalProperties.line.noFill = True
            series_obs.marker.symbol = "circle"
            series_obs.marker.size = 6

            series_sim = openpyxl.chart.Series(y2_values, x2_values, title=sensor_name + " SIM")
            series_sim.graphicalProperties.line.solidFill = SINGLE_SIM_COLOR

            if config["plot_sensor_elevation"]:
                series_sensor = openpyxl.chart.Series(y3_values, x3_values, title=sensor_name + " Sensor")
                series_sensor.graphicalProperties.line.dashStyle = "dash"
                series_sensor.graphicalProperties.line.width = 1000 / 0.08 * 1.5
                series_sensor.graphicalProperties.line.solidFill = SINGLE_SENSOR_COLOR

            if config["plot_obs"]:
                chart.series.append(series_obs)
            chart.series.append(series_sim)
            if config["plot_sensor_elevation"]:
                chart.series.append(series_sensor)

            title = sensor_name
            style_chart(chart, config, title)

            if config["scale_y_axis"]:
                chart.y_axis.scaling.min = scale_y_min(min(final_min_y), config["scale_y_axis_min_ajust"])
                chart.y_axis.scaling.max = scale_y_max(max(final_max_y), config["scale_y_axis_max_ajust"])

            if config["split_zones"]:
                zone = piezo_info[piezo_info["Name"] == sensor_name]["Zone"].values[0]
                split_sheet = dict_sheets[zone]
                split_counter = zone_positions[zone]
                split_sheet.add_chart(chart, excel_positions[split_counter])
                split_sheet.cell(name_positions[split_counter][0], name_positions[split_counter][1]).value = title
                zone_positions[zone] += 1
            else:
                chart_sheet.add_chart(chart, excel_positions[pos_counter])
                chart_sheet.cell(name_positions[new_pos_idx][0], name_positions[new_pos_idx][1]).value = title
                pos_counter += 1
                new_pos_idx += 1

    ensure_parent_dir(config["plot_output_path"])
    workbook.save(config["plot_output_path"])
    log_callback(f"Archivo generado: {config['plot_output_path']}\n")