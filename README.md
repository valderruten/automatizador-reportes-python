# Automatizador de Reportes en Excel con Python

Lee un Excel con columnas **Fecha, Cliente, Monto, Ciudad** y genera:
- Un Excel `reporte_ventas.xlsx` con hojas:
  - `Datos_Originales`
  - `Ventas_por_Ciudad`
  - `Ventas_por_Dia`
  - `Top_10_Clientes`
- Un gráfico PNG `ventas_por_ciudad.png`

## Requisitos
```bash
pip install pandas openpyxl matplotlib
```

## Uso
```bash
python automatizador_reportes.py --input ventas_demo.xlsx --output reporte_ventas.xlsx
```
