import jpype
import asposecells as cells

jpype.startJVM()
from asposecells.api import Workbook, CellArea, ValidationType, OperatorType, VisibilityType
from asposecells.api import MsoDrawingType, Color

# --- 1. Create Workbook and Sheets ---
wb = Workbook()
worksheets = wb.getWorksheets()
dashboard_sheet = worksheets.add("Dashboard")
data_sheet = worksheets.add("Data")
reports_sheet = worksheets.add("Reports")
settings_sheet = worksheets.add("Settings")
data_entry_sheet = worksheets.add("Data Entry")

# --- 2. Create VBA Modules ---
vba_project = wb.getVbaProject()
vba_modules = vba_project.getModules()
module_names = ["Module_Main", "Module_Report", "Module_Security"]
for name in module_names:
    idx = vba_modules.add(dashboard_sheet)
    module = vba_modules.get(idx)
    module.setName(name)

# --- 3. Implement UI Design ---
blue = Color.fromArgb(26, 115, 232); yellow = Color.fromArgb(244, 180, 0); green = Color.fromArgb(15, 157, 88); red = Color.fromArgb(219, 68, 55)
theme_colors = [blue, yellow, green, red, blue]
logo_shape = dashboard_sheet.getShapes().addShape(MsoDrawingType.RECTANGLE, 0, 0, 0, 0, 60, 200)
logo_shape.getTextBody().setText("NjiraImpact Logo"); logo_font = logo_shape.getFont(); logo_font.setName("Calibri"); logo_font.setSize(14); logo_font.setBold(True)

# --- 4. Implement Dashboard ---
shapes = dashboard_sheet.getShapes()
buttons = {"Add New Transaction": "Module_Main.GoToDataEntry", "View Transactions": "Module_Report.ViewTransactions",
           "Generate Monthly Report": "Module_Report.GenerateMonthlyReport", "Check Balance": "Module_Main.CheckBalance", "Export to PDF": "Module_Main.ExportToPDF"}
for i, (text, macro) in enumerate(buttons.items()):
    shape = shapes.addShape(MsoDrawingType.RECTANGLE, 2 + i * 2, 0, 2, 0, 40, 150)
    shape.getTextBody().setText(text); shape.setMacroName(macro); shape.getFill().getSolidFill().setColor(theme_colors[i])
    font = shape.getFont(); font.setName("Calibri"); font.setSize(11)

metrics = ["Total Cash Received", "Total Cash Spent", "Current Balance", "Transactions This Month"]
for i, text in enumerate(metrics):
    label_shape = shapes.addShape(MsoDrawingType.RECTANGLE, 2 + i * 2, 0, 5, 0, 40, 150); label_shape.getTextBody().setText(text)
    value_shape = shapes.addShape(MsoDrawingType.RECTANGLE, 2 + i * 2, 0, 7, 0, 40, 150); value_shape.getTextBody().setText("0.00"); value_shape.setName(text)
    for shape in [label_shape, value_shape]:
        font = shape.getFont(); font.setName("Calibri"); font.setSize(11)

# --- 5. Implement Data Entry Sheet ---
headers = ["Date", "Transaction Type", "Category", "Amount", "Description", "Paid To/From", "Reference"]
for i, header in enumerate(headers): data_entry_sheet.getCells().get(0, i).putValue(header)
validations = data_entry_sheet.getValidations()
area = CellArea(); area.StartRow = 1; area.EndRow = 1000; area.StartColumn = 0; area.EndColumn = 0; validations.get(validations.add(area)).setType(ValidationType.DATE)
area = CellArea(); area.StartRow = 1; area.EndRow = 1000; area.StartColumn = 1; area.EndColumn = 1; validations.get(validations.add(area)).setType(ValidationType.LIST); validations.get(validations.getCount()-1).setFormula1('"Cash In,Cash Out"')
area = CellArea(); area.StartRow = 1; area.EndRow = 1000; area.StartColumn = 2; area.EndColumn = 2; validations.get(validations.add(area)).setType(ValidationType.LIST); validations.get(validations.getCount()-1).setFormula1("=Settings!B2:B10")
area = CellArea(); area.StartRow = 1; area.EndRow = 1000; area.StartColumn = 3; area.EndColumn = 3; validations.get(validations.add(area)).setType(ValidationType.DECIMAL); validations.get(validations.getCount()-1).setOperator(OperatorType.GREATER_THAN); validations.get(validations.getCount()-1).setFormula1("0")
shapes = data_entry_sheet.getShapes()
button = shapes.addShape(MsoDrawingType.RECTANGLE, 0, 0, 8, 0, 40, 150); button.getTextBody().setText("Save Transaction"); button.setMacroName("Module_Main.SaveTransaction")

# --- 6. Implement Data Storage & Protection ---
headers = ["Date", "Type", "Category", "Description", "Paid To", "Reference", "Amount", "Balance"]
for i, header in enumerate(headers): data_sheet.getCells().get(0, i).putValue(header)
data_sheet.setVisibilityType(VisibilityType.VERY_HIDDEN); data_sheet.protect(1, "admin", None)
hide_button = data_sheet.getShapes().addShape(MsoDrawingType.RECTANGLE, 0, 0, 0, 0, 40, 150)
hide_button.getTextBody().setText("Hide & Return to Dashboard"); hide_button.setMacroName("Module_Security.HideDataSheet")

# --- 7. Implement Admin Panel ---
settings_sheet.getCells().get("A1").putValue("Opening Balance:"); settings_sheet.getCells().get("B1").putValue(5000)
settings_sheet.getCells().get("A2").putValue("Cash Categories:")
categories = ["Food", "Transport", "Supplies", "Utilities", "Other"]
for i, cat in enumerate(categories): settings_sheet.getCells().get(i + 1, 1).putValue(cat)
admin_shapes = settings_sheet.getShapes()
admin_shapes.addShape(MsoDrawingType.RECTANGLE, 1, 0, 4, 0, 40, 150).getTextBody().setText("Lock Month"); admin_shapes.get(0).setMacroName("Module_Main.LockMonth")
admin_shapes.addShape(MsoDrawingType.RECTANGLE, 3, 0, 4, 0, 40, 150).getTextBody().setText("Backup Data"); admin_shapes.get(1).setMacroName("Module_Main.BackupData")
settings_sheet.protect(1, "admin", None)

# --- 8. Add All VBA Code ---
with open("final_vba.txt", "r") as f:
    vba_code = f.read().split("'--- MODULE: ")

main_vba = vba_code[1].split("---'")[0]
report_vba = vba_code[2].split("---'")[0]
security_vba = vba_code[3].split("---'")[0]

wb.getVbaProject().getModules().get(0).setCodes(main_vba)
wb.getVbaProject().getModules().get(1).setCodes(report_vba)
wb.getVbaProject().getModules().get(2).setCodes(security_vba)

# --- Save Workbook ---
wb.save("NjiraImpact_Petty_Cash.xlsm")
print("Excel file built successfully.")
jpype.shutdownJVM()
