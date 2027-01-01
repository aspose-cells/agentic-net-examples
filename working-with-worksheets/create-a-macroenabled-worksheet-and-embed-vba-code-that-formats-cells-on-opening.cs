using System;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output file path (saved in the same folder as the executable)
                string outputPath = "MacroEnabledWorkbook.xlsm";

                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet and add some sample data
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["A2"].PutValue(123);
                sheet.Cells["B2"].PutValue(456);

                // -----------------------------------------------------------------
                // Add VBA code that runs when the workbook is opened.
                // The code formats the range A1:B2 (yellow background, bold font).
                // -----------------------------------------------------------------

                // Get the VBA project associated with the workbook.
                // The VbaProject object is always available; it becomes part of the file
                // when the workbook is saved as a macro‑enabled format (XLSM).
                VbaProject vbaProject = workbook.VbaProject;

                // Add a Document‑type module (equivalent to the ThisWorkbook module).
                // The name "ThisWorkbook" is conventional for workbook‑level events.
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");

                // Retrieve the newly added module.
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // VBA code for the Workbook_Open event.
                // Note: Use CRLF (\r\n) for line breaks as required by the Aspose.Cells API.
                vbaModule.Codes =
                    "Private Sub Workbook_Open()\r\n" +
                    "    Dim ws As Worksheet\r\n" +
                    "    Set ws = ThisWorkbook.Worksheets(1)\r\n" +
                    "    ws.Range(\"A1:B2\").Interior.Color = RGB(255, 255, 0)\r\n" +
                    "    ws.Range(\"A1:B2\").Font.Bold = True\r\n" +
                    "End Sub";

                // Save the workbook as a macro‑enabled file (XLSM).
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Macro‑enabled workbook created successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred while creating the macro‑enabled workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}