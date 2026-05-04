"""
NTDIR - Negative Test Data Input Request
Genera archivos Excel con patrones de bytes NO aleatorios.
Cada fila = 32 bytes.
"""

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os
import glob
import csv
import random

OUTPUT_DIR = "output"
BYTES_PER_ROW = 32
ROWS_PER_CSV1 = 1000
ROWS_PER_CSV2 = 1000
ROWS_PER_CSV3 = 100
ROWS_PER_CSV4 = 100 
ROWS_PER_CSV5 = 99
ROWS_PER_CSV6 = 0
ROWS_PER_CSV7 = 100
ROWS_PER_CSV8 = 100



# ============================================================
# FUNCIONES DE ESTILO Y ESCRITURA EN EXCEL
# ============================================================

# Create_header_style define el estilo para los encabezados de las tablas, con fuente en negrita, color blanco, fondo azul y alineación centrada.
def create_header_style():
    return {
        "font": Font(bold=True, color="FFFFFF", size=10),
        "fill": PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid"),
        "alignment": Alignment(horizontal="center", vertical="center"),
        "border": Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        ),
    }

# Create_cell_style define el estilo para las celdas de datos, con fuente Consolas, tamaño 10, alineación centrada y bordes delgados.
def create_cell_style():
    return {
        "font": Font(name="Consolas", size=10),
        "alignment": Alignment(horizontal="center", vertical="center"),
        "border": Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        ),
    }

# apply_style es una función auxiliar que aplica un diccionario de estilos a una celda de Excel.
def apply_style(cell, style_dict):
    for attr, value in style_dict.items():
        setattr(cell, attr, value)


# write_table es la función principal para escribir una tabla de datos en la hoja de Excel, incluyendo el título, encabezados y los datos formateados en hexadecimal.
def write_table(ws, start_row, table_num, data_rows):
    """Escribe una tabla de 10x32 bytes en la hoja."""
    header_style = create_header_style()
    cell_style = create_cell_style()

    # Titulo de la tabla
    title_cell = ws.cell(row=start_row, column=1, value=f"Tabla {table_num + 1}")
    title_cell.font = Font(bold=True, size=12, color="1F4E79")
    ws.merge_cells(
        start_row=start_row, start_column=1,
        end_row=start_row, end_column=BYTES_PER_ROW + 1,
    )



    # Encabezados: Fila | Byte0 | Byte1 | ... | Byte31
    #header_row = start_row + 1
    #headers = ["Fila"] + [f"B{i:02d}" for i in range(BYTES_PER_ROW)]
    #for col, header in enumerate(headers, 1):
    #   cell = ws.cell(row=header_row, column=col, value=header)
    #   apply_style(cell, header_style)



    # Datos
    for row_idx, row_data in enumerate(data_rows):
        excel_row = header_row + 1 + row_idx
        # Numero de fila
        row_label_cell = ws.cell(row=excel_row, column=1, value=row_idx + 1)
        apply_style(row_label_cell, cell_style)
        row_label_cell.font = Font(name="Consolas", size=10, bold=True)

        for col_idx, byte_val in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=col_idx + 2, value=f"{byte_val:02X}")
            apply_style(cell, cell_style)

    # Retorna la siguiente fila disponible (con espacio)
    return header_row + 1 + ROWS_PER_TABLE + 2


def adjust_column_widths(ws):
    ws.column_dimensions["A"].width = 6
    for col in range(2, BYTES_PER_ROW + 2):
        ws.column_dimensions[get_column_letter(col)].width = 5


def generate_workbook(filename, pattern_func, description):
    """Genera un archivo Excel con 1 tabla usando la funcion de patron dada."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Descripcion en la primera fila
    desc_cell = ws.cell(row=1, column=1, value=description)
    desc_cell.font = Font(bold=True, size=14, color="2E75B6")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=BYTES_PER_ROW + 1)

    current_row = 3
    for table_idx in range(NUM_TABLES):
        data = pattern_func(table_idx)
        current_row = write_table(ws, current_row, table_idx, data)

    adjust_column_widths(ws)

    filepath = os.path.join(OUTPUT_DIR, filename)
    wb.save(filepath)
    print(f"  Generado: {filepath}")


# ============================================================
# PATRONES DETERMINISTAS
# ============================================================

def pattern_all_zeros(table_idx):
    """Todas las filas con 0x00."""
    return [[0x00] * BYTES_PER_ROW for _ in range(ROWS_PER_TABLE)]


def pattern_all_ff(table_idx):
    """Todas las filas con 0xFF."""
    return [[0xFF] * BYTES_PER_ROW for _ in range(ROWS_PER_TABLE)]


def pattern_sequential(table_idx):
    """Bytes secuenciales 0x00..0xFF, continuo entre filas y tablas."""
    rows = []
    base = (table_idx * ROWS_PER_TABLE * BYTES_PER_ROW) % 256
    for row_idx in range(ROWS_PER_TABLE):
        start = (base + row_idx * BYTES_PER_ROW) % 256
        row = [(start + i) % 256 for i in range(BYTES_PER_ROW)]
        rows.append(row)
    return rows


def pattern_counting_up(table_idx):
    """Cada fila cuenta de 0x00 a 0x1F (0-31)."""
    return [list(range(BYTES_PER_ROW)) for _ in range(ROWS_PER_TABLE)]


def pattern_alternating_aa_55(table_idx):
    """Alterna entre 0xAA y 0x55 por byte."""
    rows = []
    for row_idx in range(ROWS_PER_TABLE):
        if (row_idx + table_idx) % 2 == 0:
            row = [0xAA if i % 2 == 0 else 0x55 for i in range(BYTES_PER_ROW)]
        else:
            row = [0x55 if i % 2 == 0 else 0xAA for i in range(BYTES_PER_ROW)]
        rows.append(row)
    return rows


def pattern_repeated_byte(table_idx):
    """Cada tabla repite un byte fijo: tabla 0 -> 0x00, tabla 1 -> 0x11, ..., tabla 9 -> 0x99."""
    byte_val = table_idx * 0x11  # 0x00, 0x11, 0x22, ..., 0x99
    return [[byte_val] * BYTES_PER_ROW for _ in range(ROWS_PER_TABLE)]


def pattern_walking_ones(table_idx):
    """Bit caminante: 0x01, 0x02, 0x04, 0x08, ..., ciclico."""
    rows = []
    for row_idx in range(ROWS_PER_TABLE):
        row = []
        for i in range(BYTES_PER_ROW):
            bit_pos = (table_idx * ROWS_PER_TABLE * BYTES_PER_ROW + row_idx * BYTES_PER_ROW + i) % 8
            row.append(1 << bit_pos)
        rows.append(row)
    return rows


def pattern_walking_zeros(table_idx):
    """Bit caminante inverso: 0xFE, 0xFD, 0xFB, ..., ciclico."""
    rows = []
    for row_idx in range(ROWS_PER_TABLE):
        row = []
        for i in range(BYTES_PER_ROW):
            bit_pos = (table_idx * ROWS_PER_TABLE * BYTES_PER_ROW + row_idx * BYTES_PER_ROW + i) % 8
            row.append(0xFF ^ (1 << bit_pos))
        rows.append(row)
    return rows


def pattern_incremental_per_table(table_idx):
    """Cada tabla incrementa el byte base: tabla 0 -> todo 0x10, tabla 1 -> todo 0x20, etc."""
    byte_val = (table_idx + 1) * 0x10  # 0x10, 0x20, ..., 0xA0
    return [[byte_val] * BYTES_PER_ROW for _ in range(ROWS_PER_TABLE)]


def pattern_checkerboard(table_idx):
    """Patron tablero de ajedrez: alterna 0x00 y 0xFF."""
    rows = []
    for row_idx in range(ROWS_PER_TABLE):
        row = []
        for i in range(BYTES_PER_ROW):
            if (row_idx + i + table_idx) % 2 == 0:
                row.append(0x00)
            else:
                row.append(0xFF)
        rows.append(row)
    return rows


# ============================================================
# MAIN
# ============================================================

def build_combined_table(file_idx):
    """
    Construye una tabla combinada de numeros random de 1000 filas x 32 bytes, 1 sample por fila con numeros random y y hexadecimales, con una fila de puras 0xFFs bytes.
  
    """
    rows = []

    # Fila 1: Todo 0x00
    rows.append([0x00] * BYTES_PER_ROW)

    # Fila 2: Todo 0xFF
    rows.append([0xFF] * BYTES_PER_ROW)

    # Fila 3: Secuencial hex con offset por archivo
    start = (file_idx * BYTES_PER_ROW) % 256
    rows.append([(start + i) % 256 for i in range(BYTES_PER_ROW)])

    # Fila 4: Conteo 0x00 a 0x1F
    rows.append(list(range(BYTES_PER_ROW)))

    # Fila 5: Alternancia AA/55
    if file_idx % 2 == 0:
        rows.append([0xAA if i % 2 == 0 else 0x55 for i in range(BYTES_PER_ROW)])
    else:
        rows.append([0x55 if i % 2 == 0 else 0xAA for i in range(BYTES_PER_ROW)])

    # Fila 6: Byte repetitivo (distinto por archivo: 0x00, 0x11, 0x22, ..., 0x99)
    rep_byte = file_idx * 0x11
    rows.append([rep_byte] * BYTES_PER_ROW)

    # Fila 7: Walking ones con offset
    rows.append([1 << ((file_idx * BYTES_PER_ROW + i) % 8) for i in range(BYTES_PER_ROW)])

    # Fila 8: Walking zeros con offset
    rows.append([0xFF ^ (1 << ((file_idx * BYTES_PER_ROW + i) % 8)) for i in range(BYTES_PER_ROW)])

    # Fila 9: Byte incremental por archivo (0x10, 0x20, ..., 0xA0)
    inc_byte = ((file_idx + 1) * 0x10) % 256
    rows.append([inc_byte] * BYTES_PER_ROW)

    # Fila 10: Checkerboard 00/FF
    rows.append([0x00 if (file_idx + i) % 2 == 0 else 0xFF for i in range(BYTES_PER_ROW)])

    return rows


ROW_LABELS = [
    "All 00",
    "All FF",
    "Secuencial Hex",
    "Conteo 00-1F",
    "Alterna AA/55",
    "Byte Repetitivo",
    "Walking Ones",
    "Walking Zeros",
    "Incremental",
    "Checkerboard",
]


def write_combined_table(ws, start_row, table_num, data_rows):
    """Escribe una tabla combinada con etiquetas descriptivas por fila."""
    header_style = create_header_style()
    cell_style = create_cell_style()

    # Titulo de la tabla
    title_cell = ws.cell(row=start_row, column=1, value=f"Tabla {table_num + 1}")
    title_cell.font = Font(bold=True, size=12, color="1F4E79")
    ws.merge_cells(
        start_row=start_row, start_column=1,
        end_row=start_row, end_column=BYTES_PER_ROW + 2,
    )

    # Encabezados: Patron | Fila | Byte0 | ... | Byte31
    header_row = start_row + 1
    headers = ["Patron", "Fila"] + [f"B{i:02d}" for i in range(BYTES_PER_ROW)]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=col, value=header)
        apply_style(cell, header_style)

    # Datos
    for row_idx, row_data in enumerate(data_rows):
        excel_row = header_row + 1 + row_idx

        # Etiqueta del patron
        label_cell = ws.cell(row=excel_row, column=1, value=ROW_LABELS[row_idx])
        apply_style(label_cell, cell_style)
        label_cell.font = Font(name="Consolas", size=9, italic=True)

        # Numero de fila
        num_cell = ws.cell(row=excel_row, column=2, value=row_idx + 1)
        apply_style(num_cell, cell_style)
        num_cell.font = Font(name="Consolas", size=10, bold=True)

        for col_idx, byte_val in enumerate(row_data):
            cell = ws.cell(row=excel_row, column=col_idx + 3, value=f"{byte_val:02X}")
            apply_style(cell, cell_style)

    return header_row + 1 + ROWS_PER_TABLE + 2


def adjust_combined_widths(ws):
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 6
    for col in range(3, BYTES_PER_ROW + 3):
        ws.column_dimensions[get_column_letter(col)].width = 5


def clean_output_dir():
    """Elimina archivos generados anteriormente (.xlsx, .pdf y .csv) del directorio de salida."""
    for ext in ("*.xlsx", "*.pdf", "*.csv"):
        for filepath in glob.glob(os.path.join(OUTPUT_DIR, ext)):
            os.remove(filepath)
            print(f"  Eliminado: {filepath}")


# ============================================================
# NEGATIVE TEST DATA - Generación de archivos CSV de prueba
# ============================================================

def write_csv(filename, rows, description=""):
    """Escribe un archivo CSV en el directorio output."""
    filepath = os.path.join(OUTPUT_DIR, filename)
    with open(filepath, 'w', newline='') as f:
        writer = csv.writer(f)
        writer.writerows(rows)
    print(f"  Generado: {filepath}")


def generate_random_byte_sample():
    """Genera un sample de 32 bytes aleatorios como lista."""
    return [random.randint(0, 255) for _ in range(BYTES_PER_ROW)]


def create_csv_table(samples):
    """Crea filas CSV sin encabezado, con formato: Row, B00..B31."""
    rows = []

    for row_idx, sample in enumerate(samples, 1):
        row_data = [f"{byte:02X}" for byte in sample]
        rows.append([row_idx] + row_data)

    return rows


def build_random_samples(total_samples, seed):
    """Crea una tabla de samples random deterministas."""
    rng = random.Random(seed)
    return [[rng.randint(0, 255) for _ in range(BYTES_PER_ROW)] for _ in range(total_samples)]


def build_special_row_samples(total_samples, seed, special_byte):
    """Crea una tabla random y reemplaza exactamente una fila por FF o 00."""
    samples = build_random_samples(total_samples, seed)
    rng = random.Random(seed + special_byte + total_samples)
    special_index = rng.randint(0, total_samples - 1)
    samples[special_index] = [special_byte] * BYTES_PER_ROW
    return samples


def build_duplicate_samples(total_samples, duplicate_count, seed):
    """Genera 'total_samples' samples random y hace que exactamente 'duplicate_count'
    filas adicionales sean copias exactas de la primera fila, distribuidas al final."""
    rng = random.Random(seed)
    samples = [[rng.randint(0, 255) for _ in range(BYTES_PER_ROW)] for _ in range(total_samples)]
    source_sample = samples[0][:]
    # Reemplazar las últimas duplicate_count posiciones con copias del sample fuente
    for i in range(duplicate_count):
        samples[total_samples - 1 - i] = source_sample[:]
    return samples


def build_visible_pattern_samples(total_samples, seed):
    """Genera datos con un patrón claramente visible al inicio."""
    patterned_rows = []
    pattern_count = min(100, total_samples)

    for row_idx in range(pattern_count):
        patterned_rows.append([(row_idx + col_idx) % 256 for col_idx in range(BYTES_PER_ROW)])

    if total_samples > pattern_count:
        patterned_rows.extend(build_random_samples(total_samples - pattern_count, seed))

    return patterned_rows


def build_hidden_pattern_samples(total_samples):
    """Genera datos no random pero sin patrón visual claro en heatmap."""
    samples = []
    for row_idx in range(total_samples):
        row = []
        row_xor = 0

        for col_idx in range(BYTES_PER_ROW - 1):
            # Mezcla determinística (hash-like) para evitar bandas diagonales obvias.
            mixed = ((row_idx + 1) * 0x45D9F3B) ^ ((col_idx + 1) * 0x27D4EB2D) ^ 0x9E3779B9
            mixed &= 0xFFFFFFFF
            mixed ^= (mixed >> 16)
            mixed = (mixed * 0x7FEB352D) & 0xFFFFFFFF
            mixed ^= (mixed >> 15)
            mixed = (mixed * 0x846CA68B) & 0xFFFFFFFF
            mixed ^= (mixed >> 16)

            byte_val = mixed & 0xFF
            row.append(byte_val)
            row_xor ^= byte_val

        # Regla fija por fila: el último byte depende de los anteriores (no random real).
        row.append((row_xor ^ ((row_idx * 29 + 0x5A) & 0xFF)) & 0xFF)
        samples.append(row)
    return samples


def build_alternating_row_samples(total_samples):
    """Filas alternas: impares todo 0x00, pares todo 0xFF."""
    samples = []
    for row_idx in range(total_samples):
        byte_val = 0xFF if row_idx % 2 == 0 else 0x00
        samples.append([byte_val] * BYTES_PER_ROW)
    return samples



def create_timestamp_table(pinned_timestamps=5, set_count=5, seed=9001, separator_cols=8):
    """Genera CSV ancho tipo TimedChallenges: 1 fila por set.

    Cada fila contiene N bloques: [timestamp, 32 bytes hex], separados por columnas vacias.
    Requisito TS003: mostrar patrón claro en timestamp 2 y 4.
    """
    rows = []

    for set_idx in range(1, set_count + 1):
        row = []

        for ts_idx in range(1, pinned_timestamps + 1):
            # Timestamps pinneados con ligera variación por set, similar al archivo ejemplo.
            base_time = 3.26 + (ts_idx - 1) * 0.61
            rng_time = random.Random(seed + (ts_idx * 101) + (set_idx * 17))
            timestamp = base_time + rng_time.uniform(0.0, 0.02)
            row.append(f"{timestamp:.5f}")

            if ts_idx == 2:
                # Patrón rampa fuerte (subida continua) para hacerlo muy evidente en line chart.
                sample = [((byte_idx * 8) + ((set_idx - 1) * 3)) % 256 for byte_idx in range(BYTES_PER_ROW)]
            elif ts_idx == 4:
                # Patrón onda cuadrada alta/baja para un contraste visual extremo en t4.
                high = (0xF0 - ((set_idx - 1) * 8)) & 0xFF
                low = (0x20 + ((set_idx - 1) * 8)) & 0xFF
                sample = [high if (byte_idx % 4 in (0, 1)) else low for byte_idx in range(BYTES_PER_ROW)]
            else:
                # Timestamps restantes: no random real (determinista), pero sin patrón obvio.
                rng = random.Random(seed + (ts_idx * 2003) + (set_idx * 313))
                sample = [rng.randint(0, 255) for _ in range(BYTES_PER_ROW)]

            row.extend([f"{byte:02X}" for byte in sample])

            if ts_idx < pinned_timestamps:
                row.extend([""] * separator_cols)

        rows.append(row)

    return rows


def is_all_ff_row(row_data):
    """Verifica si una fila contiene solo FF (excluyendo la primera columna de número de fila)."""
    return all(byte.upper() == "FF" for byte in row_data[1:])


def is_all_00_row(row_data):
    """Verifica si una fila contiene solo 00 (excluyendo la primera columna de número de fila)."""
    return all(byte.upper() == "00" for byte in row_data[1:])


def find_duplicate_rows(csv_rows):
    """Encuentra índices de filas duplicadas (índices 1-based)."""
    data_rows = csv_rows
    duplicates = set()
    
    for i in range(len(data_rows)):
        for j in range(i + 1, len(data_rows)):
            if data_rows[i][1:] == data_rows[j][1:]:  # Comparar excluyendo el Row number
                duplicates.add(i + 1)
                duplicates.add(j + 1)
    
    return duplicates


def write_csv_with_excel(filename, csv_rows):
    """Escribe un archivo CSV en el directorio output."""
    filepath_csv = os.path.join(OUTPUT_DIR, filename)
    with open(filepath_csv, 'w', newline='') as f:
        writer = csv.writer(f)
        writer.writerows(csv_rows)
    print(f"  Generado: {filepath_csv}")


def generate_negative_test_data():
    """Genera los CSV secuenciales con los escenarios definidos."""
    print("\nGenerando CSV secuenciales por escenario...")
    print("-" * 60)

    scenarios = [
        ("ndg_01.csv", create_csv_table(build_special_row_samples(1000, 1001, 0xFF))),
        ("ndg_02.csv", create_csv_table(build_special_row_samples(1000, 1002, 0x00))),
        ("ndg_03.csv", create_csv_table(build_duplicate_samples(100, 1, 1003))),
        ("ndg_04.csv", create_csv_table(build_duplicate_samples(100, 3, 1004))),
        ("ndg_05.csv", create_csv_table(build_random_samples(99, 1005))),
        ("ndg_06.csv", create_csv_table([])),
        ("ndg_07.csv", create_csv_table(build_visible_pattern_samples(100, 1007))),
        ("ndg_08.csv", create_csv_table(build_hidden_pattern_samples(100))),
        ("ndg_09.csv", create_timestamp_table(5, 5)),
        ("ndg_10.csv", create_csv_table(build_alternating_row_samples(100))),
    ]

    for filename, rows in scenarios:
        write_csv_with_excel(filename, rows)

    print("-" * 60)


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("Limpiando archivos anteriores...")
    clean_output_dir()

    print("=" * 60)
    print("NTDIR - Negative Test Data Input Request")
    print("Generando archivos CSV...")
    print("Formato: 1 tabla por archivo, 1000 samples por CSV")
    print("=" * 60)

    # Generar archivos CSV de Negative Test Data
    generate_negative_test_data()

    print("=" * 60)
    print(f"Completado. Archivos generados en '{OUTPUT_DIR}/'")
    print("=" * 60)


if __name__ == "__main__":
    main()
