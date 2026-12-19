// Title: Export a single worksheet to HTML by specifying its zero‑based index with Aspose.Cells for .NET
// Common Searches: how to export only one worksheet to HTML using Aspose.Cells in C# | Aspose.Cells HtmlSaveOptions export worksheet by index .NET | C# code to save a specific worksheet as HTML with Aspose.Cells | export active worksheet to HTML example Aspose.Cells | set worksheet index for HTML export in Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions export specific worksheet | C# export worksheet to HTML by index | zero‑based worksheet index HtmlSaveOptions | ExportActiveWorksheetOnly Aspose.Cells | save selected sheet as HTML .NET

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The program creates a workbook with two worksheets, marks the second worksheet as active, configures HtmlSaveOptions to export only the active sheet, and saves that worksheet as an HTML file named "SecondSheet.html".
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with two worksheets
                Workbook workbook = new Workbook();

                // Populate the first worksheet (index 0)
                Worksheet sheet0 = workbook.Worksheets[0];
                sheet0.Name = "FirstSheet";
                sheet0.Cells["A1"].PutValue("This is the first worksheet.");
                sheet0.Cells["A2"].PutValue(DateTime.Now);

                // Add a second worksheet (index 1) and populate it
                int secondIndex = workbook.Worksheets.Add();
                Worksheet sheet1 = workbook.Worksheets[secondIndex];
                sheet1.Name = "SecondSheet";
                sheet1.Cells["A1"].PutValue("This is the second worksheet.");
                sheet1.Cells["A2"].PutValue(12345);

                // Set the worksheet to be exported as the active sheet
                workbook.Worksheets.ActiveSheetIndex = 1; // zero‑based index of the second sheet

                // Configure HtmlSaveOptions to export only the active worksheet
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true
                };

                // Define output file path
                string outputPath = "SecondSheet.html";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully exported worksheet index 1 to HTML file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
