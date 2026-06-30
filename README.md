# Automatización de Nómina — Soluciones Tecnológicas del Huila S.A.S.

Script en Python (OpenPyXL) que automatiza el cálculo de la nómina mensual de 10
empleados y genera el archivo `nomina_empresa.xlsx` con dos hojas: **Nómina Junio
2026** y **Resumen Gerencial**.

## Contenido del repositorio

| Archivo | Descripción |
|---|---|
| `nomina_empresa.py` | Script principal con OpenPyXL (crea el Excel, aplica reglas de negocio y formato). |
| `nomina_empresa.xlsx` | Reporte generado (10 empleados + resumen gerencial). |
| `nomina_empresa` / `nomina_empresa.exe` | Ejecutable generado con PyInstaller. |
| `README.md` | Este documento. |

## Reglas de negocio aplicadas

- Auxilio de transporte: $200.000 si el salario es ≤ $2.847.000.
- Valor hora = Salario / 240.
- Valor hora extra = Valor hora × 1.25.
- Total horas extras = Horas extras × Valor hora extra.
- Devengado = Salario + Auxilio + Total horas extras.
- Salud = Devengado × 4%.
- Pensión = Devengado × 4%.
- Neto a pagar = Devengado − Salud − Pensión.

La hoja **Resumen Gerencial** usa fórmulas nativas de Excel (`SUM`, `AVERAGE`,
`MAX`, `MIN`, `INDEX/MATCH`) para que los indicadores se recalculen
automáticamente si cambian los datos de la nómina.

## Cómo ejecutar

```bash
pip install openpyxl
python nomina_empresa.py
```

Esto genera (o regenera) `nomina_empresa.xlsx` en la misma carpeta.

## Generar el ejecutable (.exe)

```bash
pip install pyinstaller
pyinstaller --onefile --name nomina_empresa nomina_empresa.py
```

> **Nota:** PyInstaller compila para el sistema operativo en el que se ejecuta.
> Para obtener un `.exe` de Windows, este comando debe correrse **en una máquina
> Windows** (o un runner de GitHub Actions con `windows-latest`). El ejecutable
> incluido en `dist/` en este entorno es un binario Linux equivalente, ya que el
> script se generó en un contenedor Linux.

## Análisis de resultados

1. **¿Cuál fue el valor total pagado por la empresa en nómina?**
   $31.845.895,83 (suma del Neto a Pagar de los 10 empleados).

2. **¿Cuánto dinero se descontó por salud?**
   $1.384.604,17 (4% del total devengado).

3. **¿Cuánto dinero se descontó por pensión?**
   $1.384.604,17 (4% del total devengado, igual a salud).

4. **¿Cuál empleado recibió el mayor pago?**
   Andrés Felipe Mora (DevOps Engineer), con un neto a pagar de $4.767.708,33.

5. **¿Qué ventajas tiene automatizar la nómina mediante Python?**
   Elimina errores de cálculo manual y redondeo, reduce el tiempo de
   procesamiento de horas a segundos, garantiza que las reglas de negocio
   (auxilio de transporte, horas extra, deducciones) se apliquen de forma
   consistente a todos los empleados, facilita la trazabilidad y auditoría al
   dejar fórmulas verificables, y permite escalar fácilmente de 10 a cientos de
   empleados sin rediseñar el proceso.

## Subir a GitHub

```bash
git init
git add nomina_empresa.py nomina_empresa.xlsx README.md
git commit -m "Automatización de nómina con OpenPyXL - EA1"
git branch -M main
git remote add origin <URL_DEL_REPOSITORIO_SUMINISTRADO_POR_EL_INSTRUCTOR>
git push -u origin main
```
