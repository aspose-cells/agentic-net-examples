using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Vba;

namespace AsposeCellsButtonVbaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (macro‑enabled by default when we add VBA)
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add a Forms button to the worksheet
                // ------------------------------------------------------------
                // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height (px), width (px)
                Button button = sheet.Shapes.AddButton(
                    topRow: 2,      // Row index (0‑based)
                    top: 5,         // Pixels from the top of the row
                    leftColumn: 2, // Column index (0‑based)
                    left: 5,        // Pixels from the left of the column
                    height: 30,
                    width: 100);

                // Configure button appearance
                button.Name = "HighlightRowButton";
                button.Text = "Highlight Row";
                button.AlternativeText = "Click to highlight the active row";

                // ------------------------------------------------------------
                // 2. Create a VBA module with the macro that highlights the active row
                // ------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;

                // Add a standard module (use Class type as the enum does not contain Standard)
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "HighlightModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // VBA code: highlights the entire row of the active cell with a yellow background
                string macroCode = @"
Sub HighlightActiveRow()
    Dim targetRow As Range
    Set targetRow = ActiveSheet.Rows(ActiveCell.Row)
    targetRow.Interior.ColorIndex = 6   ' Yellow
End Sub
";

                vbaModule.Codes = macroCode.Trim();

                // ------------------------------------------------------------
                // 3. Link the button to the macro
                // ------------------------------------------------------------
                // The MacroName must match the Sub name defined in the VBA module
                button.MacroName = "HighlightActiveRow";

                // ------------------------------------------------------------
                // 4. Save the workbook as a macro‑enabled file
                // ------------------------------------------------------------
                string outputPath = "ButtonWithHighlightMacro.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel, click the button, and the active row will be highlighted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}