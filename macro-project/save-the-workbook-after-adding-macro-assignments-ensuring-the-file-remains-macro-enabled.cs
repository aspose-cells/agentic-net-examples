// Title: Create and save a macro‑enabled XLSM workbook with a VBA button using Aspose.Cells for .NET
// Common Searches: how to add a VBA button that runs a macro and save as .xlsm using Aspose.Cells C# | Aspose.Cells .NET save workbook with VBA module and button shape | programmatically assign a macro to a form control button in an XLSM file with Aspose.Cells | generate macro‑enabled Excel file with button that triggers HelloMacro in C# | preserve VBA project when re‑saving an XLSM workbook using Aspose.Cells
// Tags: add procedural VBA module Aspose.Cells | assign macro to form control button Aspose.Cells | save macro‑enabled XLSM file Aspose.Cells | reload workbook to access VbaProject Aspose.Cells | create button shape with macro assignment C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.Drawing;

namespace AsposeCellsMacroDemo
{
    // The example creates a new workbook, inserts sample data, saves a temporary XLSM to obtain a VbaProject, adds a procedural VBA module containing a simple macro, places a button shape on the sheet, assigns the macro to the button, and finally saves the workbook as a macro‑enabled XLSM file while cleaning up the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output paths
            string outputFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "AsposeCellsMacroDemo");
            Directory.CreateDirectory(outputFolder);
            string tempXlsmPath = Path.Combine(outputFolder, "temp.xlsm");
            string finalXlsmPath = Path.Combine(outputFolder, "WorkbookWithMacro.xlsm");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);
                cells["A4"].PutValue("Total:");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is evaluated
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Ensure the workbook has a VBA project.
                //    Save as macro‑enabled, then reload to obtain the VbaProject.
                // ------------------------------------------------------------
                workbook.Save(tempXlsmPath, SaveFormat.Xlsm);

                if (File.Exists(tempXlsmPath))
                {
                    workbook = new Workbook(tempXlsmPath); // reload to get VbaProject
                }
                else
                {
                    throw new FileNotFoundException("Temporary XLSM file was not created.", tempXlsmPath);
                }

                // ------------------------------------------------------------
                // 3. Add a VBA module with a simple macro
                // ------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject ?? throw new InvalidOperationException("VBA project could not be obtained.");
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "MyModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                StringBuilder macroBuilder = new StringBuilder();
                macroBuilder.AppendLine("Sub HelloMacro()");
                macroBuilder.AppendLine("    MsgBox \"Hello from Aspose.Cells VBA!\"");
                macroBuilder.AppendLine("End Sub");

                vbaModule.Codes = macroBuilder.ToString();

                // ------------------------------------------------------------
                // 4. Insert a button shape and assign the macro to it
                // ------------------------------------------------------------
                // Add a button (Form Control) to the worksheet
                // Parameters: upperLeftRow, upperLeftColumn, top, left, height, width
                Button button = sheet.Shapes.AddButton(1, 1, 0, 0, 30, 100);
                if (button == null)
                {
                    throw new InvalidOperationException("Failed to create a button shape.");
                }

                button.Name = "RunHelloMacroButton";
                button.AlternativeText = "Run HelloMacro";
                button.Text = "Run Macro";

                // Assign the macro. Format: "ModuleName.MacroName"
                button.MacroName = "MyModule.HelloMacro";

                // ------------------------------------------------------------
                // 5. Save the final workbook as a macro‑enabled file
                // ------------------------------------------------------------
                workbook.Save(finalXlsmPath, SaveFormat.Xlsm);

                Console.WriteLine("Workbook with macro saved successfully to:");
                Console.WriteLine(finalXlsmPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the macro‑enabled workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary file if it still exists
                if (File.Exists(tempXlsmPath))
                {
                    try { File.Delete(tempXlsmPath); } catch { /* ignore */ }
                }
            }
        }
    }
}
