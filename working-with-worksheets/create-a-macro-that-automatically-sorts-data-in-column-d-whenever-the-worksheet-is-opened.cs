// Title: Generate a macro‑enabled .xlsm workbook in C# with Aspose.Cells that automatically sorts column D on Workbook_Open
// Common Searches: how to add a Workbook_Open VBA macro that sorts a column using Aspose.Cells in C# | C# Aspose.Cells create macro‑enabled Excel file that sorts column D when opened | inject VBA code into an Aspose.Cells workbook to sort column D on open event | save an Aspose.Cells workbook as .xlsm with automatic column sorting on load | programmatically create ThisWorkbook module with sort macro using Aspose.Cells .NET
// Tags: Aspose.Cells .xlsm generation with VBA injection | C# Workbook_Open event macro creation | automatic column sorting via VBA in Aspose.Cells | ThisWorkbook module handling in Aspose.Cells | programmatic Excel sort macro using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroExample
{
    // The example creates a new workbook, fills column D with sample data, adds a VBA Workbook_Open macro that sorts the column in ascending order, ensures a VbaProject and a ThisWorkbook module exist (creating them if necessary), assigns the macro code, and saves the file as a macro‑enabled .xlsm workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and give it a friendly name
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // Populate column D with sample data (including a header)
                sheet.Cells["D1"].PutValue("Value");
                sheet.Cells["D2"].PutValue(30);
                sheet.Cells["D3"].PutValue(10);
                sheet.Cells["D4"].PutValue(20);
                sheet.Cells["D5"].PutValue(40);

                // VBA code that runs when the workbook is opened and sorts column D
                string vbaCode = @"
Option Explicit
Private Sub Workbook_Open()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(""Sheet1"")
    ' Sort the entire column D based on the values starting from D2 (header in D1)
    ws.Range(""D:D"").Sort Key1:=ws.Range(""D2""), Order1:=xlAscending, Header:=xlYes
End Sub
";

                // Ensure a VBA project exists (accessing the property creates it on demand)
                VbaProject vbaProject = workbook.VbaProject;

                // Find an existing ThisWorkbook module or create a new one
                VbaModule thisWorkbookModule = null;
                foreach (VbaModule mod in vbaProject.Modules)
                {
                    if (mod.Name.Equals("ThisWorkbook", StringComparison.OrdinalIgnoreCase))
                    {
                        thisWorkbookModule = mod;
                        break;
                    }
                }

                if (thisWorkbookModule == null)
                {
                    // Add a new ThisWorkbook module (type Document) and set its code
                    // Note: Add method signature is Add(VbaModuleType type, string name)
                    int index = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");
                    thisWorkbookModule = vbaProject.Modules[index];
                }

                // Assign the VBA code to the module
                thisWorkbookModule.Codes = vbaCode;

                // Save the workbook as a macro‑enabled file
                string outputPath = "SortedOnOpen.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved to '{outputPath}'. The macro will sort column D each time the file is opened.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
