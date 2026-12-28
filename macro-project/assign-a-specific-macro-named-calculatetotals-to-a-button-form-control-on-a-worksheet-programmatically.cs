using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Vba;   // Required for VbaModuleType

namespace AssignMacroToButton
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook (macro‑enabled)
            const string outputPath = "WorkbookWithButton.xlsm";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data that the macro will use
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(15);
                sheet.Cells["A4"].PutValue("Total");
                // The macro will fill B4 with the sum of B2:B3

                // 3. Add a Form Control button to the worksheet
                // Parameters: upperLeftRow, top, upperLeftColumn, left, height, width
                // Row/Column indices are zero‑based.
                int upperLeftRow = 5;      // Row 6 in Excel
                int top = 0;
                int upperLeftColumn = 1;   // Column B
                int left = 0;
                int height = 30;           // pixels
                int width = 100;           // pixels

                Shape button = sheet.Shapes.AddButton(upperLeftRow, top, upperLeftColumn, left, height, width);
                button.Text = "Calculate Totals";

                // 4. Assign the macro name to the button
                // The macro name must match the Sub name defined in the VBA module.
                button.MacroName = "CalculateTotals";

                // 5. Ensure the workbook has a VBA project and add the macro code
                string macroCode = @"
Sub CalculateTotals()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    ws.Range(""B4"").Formula = ""=SUM(B2:B3)""
    ws.Calculate
End Sub";

                // Add a new procedural VBA module and set its code
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "Module1");
                VbaModule vbaModule = workbook.VbaProject.Modules[moduleIndex];
                vbaModule.Codes = macroCode;

                // 6. Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("A button linked to the macro 'CalculateTotals' has been created.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}