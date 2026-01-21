#!/usr/bin/env python3
"""
Script para extraer datos de extractos de movimientos del banco en PDF a Excel.
Usa extract_text() y parseo por líneas.
"""

import pdfplumber
import pandas as pd
from pathlib import Path
import re
from typing import List, Dict, Optional
import sys


def limpiar_numero(valor: str) -> Optional[float]:
    """Convierte un número en formato español (1.234,56) a float."""
    if not valor or not valor.strip():
        return None
    valor = valor.strip().replace(".", "").replace(",", ".")
    try:
        return float(valor)
    except ValueError:
        return None


def extraer_movimientos_texto(texto: str) -> List[Dict]:
    """Extrae movimientos del texto de una página."""
    lineas = texto.split("\n")
    movimientos = []
    movimiento_actual = None

    # Patrón para detectar línea con fecha: DD-MM-YY / DD-MM
    patron_fecha = re.compile(r"^(\d{2}-\d{2}-\d{2})\s*/\s*(\d{2}-\d{2})\s+(.+)$")
    # Patrón para saldo anterior
    patron_saldo_ant = re.compile(r"SALDO ANTERIOR.*?([\d.,]+)\s*([HD])?\s*$")
    # Patrón para números al final de línea: puede haber 1, 2 o 3 números + H/D
    patron_numeros = re.compile(
        r"([\d.,]+)\s+([\d.,]+)\s*([HD])\s*$|^([\d.,]+)\s*([HD])\s*$"
    )

    for linea in lineas:
        linea = linea.strip()
        if not linea:
            continue

        # Ignorar encabezados y pies de página
        if any(
            x in linea
            for x in [
                "OPERACIÓN / VALOR",
                "LISTADO DE MOVIMIENTOS",
                "Página ",
                "EXTRACTO DE MOVIMIENTOS",
                "Santander",
                "TITULAR",
                "IBAN:",
                "Moneda:",
                "BIC:",
                "N.I.F",
                "Oficina:",
                "Fecha de envío",
                "PERIODO DEL",
                "Fondo de Garantía",
            ]
        ):
            continue

        # Ignorar saldo anterior
        if patron_saldo_ant.search(linea):
            continue

        # Buscar línea con fecha (nuevo movimiento)
        match_fecha = patron_fecha.match(linea)
        if match_fecha:
            # Guardar movimiento anterior si existe
            if movimiento_actual:
                movimientos.append(movimiento_actual)

            fecha_op = match_fecha.group(1)
            fecha_val = match_fecha.group(2)
            resto = match_fecha.group(3)

            # Extraer números del final
            concepto = resto
            pagos = None
            ingresos = None
            saldo = None
            tipo_saldo = ""

            # Buscar patrón: CONCEPTO [IMPORTE] SALDO H/D
            match_nums = re.search(
                r"^(.+?)\s+([\d.,]+)\s+([\d.,]+)\s*([HD])\s*$", resto
            )
            if match_nums:
                concepto = match_nums.group(1).strip()
                num1 = limpiar_numero(match_nums.group(2))
                saldo = limpiar_numero(match_nums.group(3))
                tipo_saldo = match_nums.group(4)
                # num1 puede ser pago o ingreso - lo determinamos después
                # Por ahora guardamos en un campo temporal
                # Convertir fecha DD-MM-YY a DD/MM/AAAA
                año = "20" + fecha_op[6:8]
                fecha_formateada = f"{fecha_op[0:2]}/{fecha_op[3:5]}/{año}"

                movimiento_actual = {
                    "Fecha": fecha_formateada,
                    "Concepto": concepto,
                    "_importe": num1,
                    "Pagos": None,
                    "Ingresos": None,
                    "Saldo": saldo,
                    "Tipo Saldo": tipo_saldo,
                }
            else:
                # Solo saldo al final
                match_solo_saldo = re.search(r"^(.+?)\s+([\d.,]+)\s*([HD])\s*$", resto)
                if match_solo_saldo:
                    concepto = match_solo_saldo.group(1).strip()
                    saldo = limpiar_numero(match_solo_saldo.group(2))
                    tipo_saldo = match_solo_saldo.group(3)

                # Convertir fecha DD-MM-YY a DD/MM/AAAA
                año = "20" + fecha_op[6:8]
                fecha_formateada = f"{fecha_op[0:2]}/{fecha_op[3:5]}/{año}"

                movimiento_actual = {
                    "Fecha": fecha_formateada,
                    "Concepto": concepto,
                    "_importe": None,
                    "Pagos": None,
                    "Ingresos": None,
                    "Saldo": saldo,
                    "Tipo Saldo": tipo_saldo,
                }

        elif movimiento_actual:
            # Línea de continuación del concepto
            # Verificar si tiene números al final
            match_nums = re.search(
                r"^(.+?)\s+([\d.,]+)\s+([\d.,]+)\s*([HD])\s*$", linea
            )
            if match_nums:
                texto_extra = match_nums.group(1).strip()
                if texto_extra:
                    movimiento_actual["Concepto"] += " " + texto_extra
                if not movimiento_actual.get("_importe"):
                    movimiento_actual["_importe"] = limpiar_numero(match_nums.group(2))
                if not movimiento_actual.get("Saldo"):
                    movimiento_actual["Saldo"] = limpiar_numero(match_nums.group(3))
                    movimiento_actual["Tipo Saldo"] = match_nums.group(4)
            else:
                match_solo_saldo = re.search(r"^(.+?)\s+([\d.,]+)\s*([HD])\s*$", linea)
                if match_solo_saldo:
                    texto_extra = match_solo_saldo.group(1).strip()
                    if texto_extra:
                        movimiento_actual["Concepto"] += " " + texto_extra
                    if not movimiento_actual.get("Saldo"):
                        movimiento_actual["Saldo"] = limpiar_numero(
                            match_solo_saldo.group(2)
                        )
                        movimiento_actual["Tipo Saldo"] = match_solo_saldo.group(3)
                else:
                    # Solo texto de continuación
                    movimiento_actual["Concepto"] += " " + linea

    # No olvidar el último movimiento
    if movimiento_actual:
        movimientos.append(movimiento_actual)

    return movimientos


def determinar_pagos_ingresos(movimientos: List[Dict]) -> List[Dict]:
    """Determina si cada importe es pago o ingreso comparando saldos."""
    saldo_anterior = None

    for mov in movimientos:
        saldo_actual = mov.get("Saldo")
        importe = mov.pop("_importe", None)

        if importe and saldo_actual and saldo_anterior:
            # Si el saldo subió, es ingreso; si bajó, es pago
            if saldo_actual > saldo_anterior:
                mov["Ingresos"] = importe
            else:
                mov["Pagos"] = importe
        elif importe:
            # Sin saldo anterior para comparar, intentar heurística por texto
            concepto = mov.get("Concepto", "").upper()
            if "A FAVOR DE" in concepto or "EMBARGO" in concepto:
                mov["Pagos"] = importe
            else:
                mov["Ingresos"] = importe

        if saldo_actual:
            saldo_anterior = saldo_actual

    return movimientos


def procesar_pdf(ruta_pdf: str, mostrar_progreso: bool = True) -> List[Dict]:
    """Procesa un PDF completo."""
    todos_movimientos = []

    with pdfplumber.open(ruta_pdf) as pdf:
        total_paginas = len(pdf.pages)

        for i, page in enumerate(pdf.pages):
            if mostrar_progreso and (i + 1) % 100 == 0:
                print(f"  Procesando página {i + 1}/{total_paginas}...")

            texto = page.extract_text()
            if texto:
                movs = extraer_movimientos_texto(texto)
                todos_movimientos.extend(movs)

    # Determinar pagos/ingresos basándose en cambios de saldo
    todos_movimientos = determinar_pagos_ingresos(todos_movimientos)

    return todos_movimientos


def main():
    # Opción 1: PDFs pasados como argumentos
    if len(sys.argv) > 1:
        pdfs = [Path(arg) for arg in sys.argv[1:]]
        for pdf in pdfs:
            if not pdf.exists():
                print(f"Error: No se encuentra el archivo '{pdf}'")
                sys.exit(1)
            if pdf.suffix.lower() != ".pdf":
                print(f"Error: '{pdf}' no es un archivo PDF")
                sys.exit(1)
    else:
        # Opción 2: Buscar en carpeta ./files
        files_dir = Path("./files")
        if files_dir.exists():
            pdfs = sorted(files_dir.glob("*.pdf")) + sorted(files_dir.glob("*.PDF"))
        else:
            pdfs = []

    if not pdfs:
        print("Uso: python main.py [archivo1.pdf] [archivo2.pdf] ...")
        print("     Si no se pasan argumentos, busca PDFs en ./files")
        sys.exit(1)

    print(f"Procesando {len(pdfs)} archivo(s) PDF:")
    for pdf in pdfs:
        print(f"  - {pdf}")

    todos_movimientos = []

    for pdf_path in pdfs:
        print(f"\nProcesando: {pdf_path.name}")
        movimientos = procesar_pdf(str(pdf_path))
        print(f"  → {len(movimientos)} movimientos extraídos")
        todos_movimientos.extend(movimientos)

    if not todos_movimientos:
        print("\nNo se encontraron movimientos en los PDFs.")
        sys.exit(1)

    # Crear DataFrame
    df = pd.DataFrame(todos_movimientos)

    # Ordenar columnas
    columnas_orden = ["Fecha", "Concepto", "Pagos", "Ingresos", "Saldo", "Tipo Saldo"]
    df = df[[c for c in columnas_orden if c in df.columns]]

    # Guardar a Excel
    output_dir = Path("./files")
    output_dir.mkdir(parents=True, exist_ok=True)
    output_file = output_dir / "extractos_banco.SECRET.xlsx"

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Movimientos", index=False)

        worksheet = writer.sheets["Movimientos"]
        anchos = {"A": 12, "B": 60, "C": 14, "D": 14, "E": 14, "F": 10}
        for col, ancho in anchos.items():
            worksheet.column_dimensions[col].width = ancho

        # Formato de 2 decimales para columnas de dinero (C, D, E = Pagos, Ingresos, Saldo)
        from openpyxl.styles import numbers

        for row in range(2, len(df) + 2):
            for col in ["C", "D", "E"]:
                cell = worksheet[f"{col}{row}"]
                if cell.value is not None:
                    cell.number_format = "#,##0.00 €"

    print(f"\n✅ Archivo Excel generado: {output_file}")
    print(f"   Total de movimientos: {len(df)}")

    # Resumen
    print("\n📊 Resumen:")
    total_pagos = df["Pagos"].sum() if "Pagos" in df.columns else 0
    total_ingresos = df["Ingresos"].sum() if "Ingresos" in df.columns else 0
    print(
        f"   Total Pagos: {total_pagos:,.2f} €"
        if pd.notna(total_pagos)
        else "   Total Pagos: 0.00 €"
    )
    print(
        f"   Total Ingresos: {total_ingresos:,.2f} €"
        if pd.notna(total_ingresos)
        else "   Total Ingresos: 0.00 €"
    )
    print(
        f"   Pérdida/Ganancia Neta: {total_ingresos - total_pagos:,.2f} €"
        if pd.notna(total_ingresos) and pd.notna(total_pagos)
        else "   Pérdida/Ganancia Neta: 0.00 €"
    )


if __name__ == "__main__":
    main()
