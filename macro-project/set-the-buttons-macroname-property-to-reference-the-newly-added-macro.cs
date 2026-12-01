// Title: How to set a Form button's MacroName to a VBA macro in a macro‑enabled workbook using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# assign VBA macro to form button MacroName property | set MacroName of a button to a Sub in an XLSM file with Aspose.Cells | create macro‑enabled workbook and bind a button to a VBA procedure using Aspose.Cells | link a worksheet form control button to a VBA macro programmatically with Aspose.Cells | add a button to a worksheet and connect it to MyMacro via Aspose.Cells API
// Tags: Aspose.Cells set button MacroName C# | macro-enabled workbook button binding Aspose.Cells | add VBA module and assign to form button Aspose.Cells | save workbook as Xlsm Aspose.Cells | create form button in worksheet Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroButtonDemo
{
    // The example creates a new workbook, adds a procedural VBA module containing a simple MsgBox macro, inserts a Form button onto the first worksheet, sets the button's MacroName property to the macro name "MyMacro" and updates the button text, then saves the workbook as a macro‑enabled XLSM file using Aspose.Cells for C#.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Add a VBA macro to the workbook.
                //    The macro will simply display a message box.
                // -----------------------------------------------------------------
                // Define the macro code.
                string macroCode = @"
Sub MyMacro()
    MsgBox ""Hello from the macro!""
End Sub
";

                // Add a standard procedural module named "Module1".
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "Module1");
                VbaModule vbaModule = workbook.VbaProject.Modules[moduleIndex];
                vbaModule.Codes = macroCode;

                // -----------------------------------------------------------------
                // 3. Add a Form button to the worksheet.
                //    The AddButton method returns a Button object (derived from Shape).
                // -----------------------------------------------------------------
                // Parameters: upper left row, upper left column, offsetX, offsetY, width, height
                // Row and column indices are zero‑based.
                int buttonRow = 2;      // third row (A=0, B=1, C=2)
                int buttonColumn = 1;   // second column (B)
                int offsetX = 0;
                int offsetY = 0;
                int buttonWidth = 120; // pixels
                int buttonHeight = 30; // pixels

                Button button = worksheet.Shapes.AddButton(buttonRow, buttonColumn, offsetX, offsetY, buttonWidth, buttonHeight);

                // -----------------------------------------------------------------
                // 4. Set the button's MacroName property to reference the newly added macro.
                // -----------------------------------------------------------------
                button.MacroName = "MyMacro";
                button.Text = "Run MyMacro";

                // -----------------------------------------------------------------
                // 5. Save the workbook as a macro‑enabled file.
                // -----------------------------------------------------------------
                string outputPath = "MacroButtonDemo.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                Console.WriteLine("The button's MacroName property has been set to \"MyMacro\".");
                Console.WriteLine("Open the file in Excel, click the button, and the macro will run.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
