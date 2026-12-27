using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroButtonDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (XLSM format is required for macros)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add a VBA macro to the workbook
                // ------------------------------------------------------------
                // Ensure a VBA project exists; Aspose.Cells creates it on demand
                string macroCode = @"
Sub MyMacro()
    MsgBox ""Hello from MyMacro!""
End Sub
";

                // Add a new procedural module named "Module1"
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "Module1");
                // Set the macro code for the module
                workbook.VbaProject.Modules[moduleIndex].Codes = macroCode;

                // ------------------------------------------------------------
                // 2. Add a button shape to the worksheet
                // ------------------------------------------------------------
                // Parameters: upperLeftRow, upperLeftColumn, top, left, width, height
                // Row/Column are zero‑based indexes.
                int upperLeftRow = 2;      // Row 3 (zero based)
                int upperLeftColumn = 1;   // Column B
                int top = 0;               // Pixel offset from the top of the cell
                int left = 0;              // Pixel offset from the left of the cell
                int width = 120;           // Width in pixels
                int height = 30;           // Height in pixels

                // Add a Form button (inherits from Shape)
                Button button = worksheet.Shapes.AddButton(upperLeftRow, upperLeftColumn, top, left, width, height);

                // Set the button's caption (optional)
                button.Text = "Run MyMacro";

                // ------------------------------------------------------------
                // 3. Link the button to the newly added macro
                // ------------------------------------------------------------
                button.MacroName = "MyMacro";

                // ------------------------------------------------------------
                // 4. Save the workbook preserving macros
                // ------------------------------------------------------------
                string outputPath = "MacroButtonDemo.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                Console.WriteLine($"Button added at row {upperLeftRow + 1}, column {upperLeftColumn + 1} with macro \"{button.MacroName}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}