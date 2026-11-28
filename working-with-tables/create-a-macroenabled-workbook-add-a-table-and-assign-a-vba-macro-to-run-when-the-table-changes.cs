// Title: Generate a macro‑enabled XLSM workbook with a ListObject table and a Worksheet_Change VBA macro using Aspose.Cells for .NET
// Common Searches: how to create an XLSM file with a table and VBA Worksheet_Change event using Aspose.Cells C# | Aspose.Cells C# add ListObject to workbook and embed VBA macro that runs on table change | programmatically attach a VBA module to a macro‑enabled workbook in .NET with Aspose.Cells | save workbook as macro enabled XLSM after adding VBA code for table change event in C# | example of adding Worksheet_Change handler to a ListObject using Aspose.Cells
// Tags: create macro enabled XLSM workbook Aspose.Cells | add ListObject table programmatically C# | embed VBA module Aspose.Cells .NET | assign Worksheet_Change event to table Aspose.Cells | save workbook as Xlsm with VBA code

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.Tables;

namespace AsposeCellsMacroExample
{
    // The example creates a new workbook, fills it with sample data, adds a ListObject covering the data range, embeds a VBA module containing Worksheet_Change and TableChanged procedures that trigger when the table is modified, and saves the file as a macro‑enabled XLSM workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output file path (will be created in the same folder as the executable)
                string outputPath = "MacroEnabledTable.xlsm";

                // Resolve the directory part of the output path; if none, use the current directory
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (string.IsNullOrEmpty(outputDir))
                {
                    outputDir = Environment.CurrentDirectory;
                }

                // Ensure the output directory exists
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate sample data (including a header row)
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Quantity");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(10);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(15);

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Orange");
                cells["C4"].PutValue(8);

                // 3. Add a table (ListObject) that covers the data range A1:C4
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 3, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                // The table already has a header row because hasHeaders = true.
                // If the API supports naming, you could set table.Name here; omitted for compatibility.

                // 4. Add a VBA module that contains a macro which runs when the table changes
                VbaProject vbaProject = workbook.VbaProject;

                // Add a standard procedural module named "TableEvents"
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "TableEvents");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // VBA code:
                // - Worksheet_Change event checks if the changed range intersects the table
                // - If it does, it calls a custom macro "TableChanged"
                string vbaCode = @"
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo ExitHandler
    Dim tbl As ListObject
    Set tbl = Me.ListObjects(""MyTable"")
    If Not Intersect(Target, tbl.Range) Is Nothing Then
        Call TableChanged
    End If
ExitHandler:
End Sub

Sub TableChanged()
    MsgBox ""The table 'MyTable' has been modified.""
End Sub
";

                vbaModule.Codes = vbaCode;

                // 5. Save the workbook as a macro‑enabled file (XLSM)
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with macro-enabled table saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
