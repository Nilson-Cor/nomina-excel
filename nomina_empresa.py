"""
Soluciones Tecnológicas del Huila S.A.S.
Automatización de Nómina con Python y OpenPyXL
SENA - ADSO - FPI EA1

Genera el archivo nomina_empresa.xlsx con:
  - Hoja "Nómina Junio 2026": datos de 10 empleados + cálculos automáticos
  - Hoja "Resumen Gerencial": indicadores con fórmulas de Excel
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ARCHIVO_SALIDA = "nomina_empresa.xlsx"
HOJA_NOMINA = "Nómina Junio 2026"
HOJA_RESUMEN = "Resumen Gerencial"

# ---------------------------------------------------------------------------
# Reglas de negocio
# ---------------------------------------------------------------------------
TOPE_AUXILIO_TRANSPORTE = 2_847_000
VALOR_AUXILIO_TRANSPORTE = 200_000
HORAS_MES = 240
FACTOR_HORA_EXTRA = 1.25
PORC_SALUD = 0.04
PORC_PENSION = 0.04

# ---------------------------------------------------------------------------
# Datos de los 10 empleados (Documento, Nombre, Cargo, Salario, Horas Extras)
# ---------------------------------------------------------------------------
EMPLEADOS = [
    (1012345678, "Ana María Torres", "Desarrolladora Senior", 4_500_000, 10),
    (1098765432, "Carlos Andrés Pérez", "Analista de Sistemas", 3_200_000, 8),
    (1023456789, "Laura Sofía Gómez", "Diseñadora UX/UI", 2_800_000, 12),
    (1087654321, "Javier Ernesto Ruiz", "Soporte Técnico", 1_800_000, 6),
    (1034567890, "Valentina Castro", "Gestora de Proyectos", 3_800_000, 5),
    (1076543210, "Miguel Ángel Díaz", "DBA", 4_200_000, 9),
    (1045678901, "Paola Andrea Silva", "QA Tester", 2_400_000, 14),
    (1065432109, "Andrés Felipe Mora", "DevOps Engineer", 5_000_000, 7),
    (1056789012, "Natalia Herrera", "Contadora", 2_600_000, 4),
    (1054321098, "Luis Eduardo Vargas", "Auxiliar Administrativo", 1_900_000, 11),
]

COLUMNAS = [
    "Documento", "Nombre", "Cargo", "Salario", "Horas\nExtras",
    "Auxilio\nTransporte", "Valor\nHora", "Valor Hora\nExtra",
    "Total Horas\nExtras", "Devengado", "Salud\n(4%)", "Pensión\n(4%)",
    "Neto a Pagar",
]

FORMATO_MONEDA = '#,##0.00" COP"'


def calcular_empleado(salario, horas_extras):
    """Aplica las reglas de negocio y retorna una tupla con todos los valores calculados."""
    auxilio = VALOR_AUXILIO_TRANSPORTE if salario <= TOPE_AUXILIO_TRANSPORTE else 0
    valor_hora = salario / HORAS_MES
    valor_hora_extra = valor_hora * FACTOR_HORA_EXTRA
    total_horas_extras = horas_extras * valor_hora_extra
    devengado = salario + auxilio + total_horas_extras
    salud = devengado * PORC_SALUD
    pension = devengado * PORC_PENSION
    neto = devengado - salud - pension
    return auxilio, valor_hora, valor_hora_extra, total_horas_extras, devengado, salud, pension, neto


def construir_hoja_nomina(wb):
    ws = wb.active
    ws.title = HOJA_NOMINA

    # Encabezados
    ws.append(COLUMNAS)
    fuente_encabezado = Font(bold=True, color="FFFFFF")
    fondo_encabezado = PatternFill("solid", fgColor="1F3864")
    alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borde_fino = Border(*([Side(style="thin")] * 4))

    for celda in ws[1]:
        celda.font = fuente_encabezado
        celda.fill = fondo_encabezado
        celda.alignment = alineacion_centro
        celda.border = borde_fino
    ws.row_dimensions[1].height = 30

    # Datos + cálculos
    columnas_moneda = {4, 6, 7, 8, 9, 10, 11, 12, 13}  # 1-indexadas
    for documento, nombre, cargo, salario, horas_extras in EMPLEADOS:
        (auxilio, valor_hora, valor_hora_extra, total_horas_extras,
         devengado, salud, pension, neto) = calcular_empleado(salario, horas_extras)
        fila = [
            documento, nombre, cargo, salario, horas_extras, auxilio,
            valor_hora, valor_hora_extra, total_horas_extras, devengado,
            salud, pension, neto,
        ]
        ws.append(fila)

    # Formato de datos: bordes y moneda
    for fila in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(COLUMNAS)):
        for celda in fila:
            celda.border = borde_fino
            if celda.column in columnas_moneda:
                celda.number_format = FORMATO_MONEDA

    # Ajuste automático de columnas
    for col_idx in range(1, len(COLUMNAS) + 1):
        letra = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[letra].width = max(max_len + 3, 12)

    ws.freeze_panes = "A2"
    return ws


def construir_hoja_resumen(wb, total_filas):
    ws = wb.create_sheet(HOJA_RESUMEN)
    rango_nombre = f"'{HOJA_NOMINA}'!B2:B{total_filas}"
    rango_salario = f"'{HOJA_NOMINA}'!D2:D{total_filas}"
    rango_neto = f"'{HOJA_NOMINA}'!M2:M{total_filas}"
    rango_salud = f"'{HOJA_NOMINA}'!K2:K{total_filas}"
    rango_pension = f"'{HOJA_NOMINA}'!L2:L{total_filas}"

    ws["A1"] = "RESUMEN GERENCIAL - NÓMINA JUNIO 2026"
    ws.merge_cells("A1:B1")
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F3864")
    ws["A1"].alignment = Alignment(horizontal="center")

    indicadores = [
        ("Indicador", "Valor"),
        ("Total Empleados", len(EMPLEADOS)),
        ("Total Nómina (Neto)", f"=SUM({rango_neto})"),
        ("Total Salud Descontada", f"=SUM({rango_salud})"),
        ("Total Pensión Descontada", f"=SUM({rango_pension})"),
        ("Promedio Salarial", f"=AVERAGE({rango_salario})"),
        ("Mayor Salario", f"=MAX({rango_salario})"),
        ("Menor Salario", f"=MIN({rango_salario})"),
        ("Empleado con Mayor Pago",
         f"=INDEX({rango_nombre},MATCH(MAX({rango_neto}),{rango_neto},0))"),
    ]

    for fila in indicadores:
        ws.append(fila)

    fuente_encabezado = Font(bold=True, color="FFFFFF")
    fondo_encabezado = PatternFill("solid", fgColor="1F3864")
    borde_fino = Border(*([Side(style="thin")] * 4))
    for celda in ws[2]:
        celda.font = fuente_encabezado
        celda.fill = fondo_encabezado
        celda.border = borde_fino

    moneda_filas = {3, 4, 5, 6, 7, 8}  # filas de la hoja con valores monetarios
    for r in range(2, ws.max_row + 1):
        for c in (1, 2):
            celda = ws.cell(row=r, column=c)
            celda.border = borde_fino
            if r in moneda_filas and c == 2:
                celda.number_format = FORMATO_MONEDA

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 30
    return ws


def main():
    wb = Workbook()
    ws_nomina = construir_hoja_nomina(wb)
    construir_hoja_resumen(wb, ws_nomina.max_row)
    wb.save(ARCHIVO_SALIDA)
    print(f"Archivo '{ARCHIVO_SALIDA}' generado con éxito.")


if __name__ == "__main__":
    main()
