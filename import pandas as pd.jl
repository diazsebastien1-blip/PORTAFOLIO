import pandas as pd

# Recreamos las tres tablas con los datos ya mostrados
results_data = [
    ["1", "Bancos +400000", "Capital social +400000"],
    ["2", "Inventario +80000", "Bancos -80000"],
    ["3", "Clientes +100000, Costo ventas +65000", "Ventas +100000, Inventario -65000"],
    ["4", "Bancos -10000", "Capital social -10000"],
    ["5", "Bancos +15000", "Clientes -15000"],
    ["6", "Equipo transporte +150000", "Bancos -150000"],
    ["7", "Gastos admin +3000", "Bancos -3000"],
    ["8", "Inventario +75000", "Proveedores +75000"],
    ["9", "Proveedores -37500", "Bancos -37500"],
    ["10", "Gastos ventas +12000, Gastos admin +15000", "Bancos -27000"],
    ["11", "Bancos +90000, Costo ventas +55000", "Ventas +90000, Inventario -55000"],
    ["12", "Gastos admin +5000", "Bancos -5000"],
    ["13", "Equipo transporte +220000", "Capital social +220000"],
    ["14", "Inventario +40000", "Bancos -40000"],
    ["15", "Clientes +80000, Costo ventas +48000", "Ventas +80000, Inventario -48000"],
]
results_df = pd.DataFrame(results_data, columns=["Transacción", "Cargos (Debe)", "Abonos (Haber)"])

balances_data = [
    ["Bancos", 210000],
    ["Inventario", 97000],
    ["Clientes", 165000],
    ["Equipo transporte", 370000],
    ["Proveedores", 37500],
    ["Capital social", 610000],
    ["Ventas", 270000],
    ["Costos de ventas", 168000],
    ["Gastos de administración", 23000],
    ["Gastos de ventas", 12000],
]
balances_df = pd.DataFrame(balances_data, columns=["Cuenta", "Saldo ($)"])

summary_data = [
    ["Total Activo", 714500],
    ["Total Pasivo", 37500],
    ["Capital social", 610000],
    ["Utilidad", 67000],
    ["Pasivo + Capital + Utilidad", 714500],
]
summary_df = pd.DataFrame(summary_data, columns=["Concepto", "Monto ($)"])

# Guardar en Excel
output_path = "/mnt/data/AnalisisEcuacionContable_Resuelto.xlsx"
with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    results_df.to_excel(writer, sheet_name="Analisis", index=False)
    balances_df.to_excel(writer, sheet_name="Saldos finales", index=False)
    summary_df.to_excel(writer, sheet_name="Resumen", index=False)

output_path
