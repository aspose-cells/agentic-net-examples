// Title: Export hidden Excel worksheets to HTML in C# using Aspose.Cells HtmlSaveOptions.ExportHiddenWorksheet
// Common Searches: C# Aspose.Cells export hidden worksheet to HTML with ExportHiddenWorksheet true | How to include hidden sheets when saving a workbook as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet example for .NET | Generate HTML from Excel workbook that contains hidden sheets using C# | Aspose.Cells export all worksheets, including hidden, to HTML file
// Tags: Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet | C# export hidden worksheet to HTML | include hidden Excel sheets in HTML output Aspose.Cells | Aspose.Cells HTML export of hidden worksheets .NET | save workbook as HTML with hidden sheets using Aspose.Cells | Aspose.Cells hide worksheet then export to HTML

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExportHiddenWorksheet
{
    // The example creates a workbook with a visible and a hidden worksheet, configures HtmlSaveOptions.ExportHiddenWorksheet = true, and saves the workbook as an HTML file that includes both worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlOutputPath = "WorkbookWithHiddenSheets.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Visible worksheet (default worksheet at index 0)
                Worksheet visibleSheet = workbook.Worksheets[0];
                visibleSheet.Name = "VisibleSheet";
                visibleSheet.Cells["A1"].PutValue("This is a visible worksheet.");
                visibleSheet.Cells["A2"].PutValue(DateTime.Now);
                visibleSheet.Cells["A3"].PutValue(12345);

                // Add a second worksheet and hide it
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "HiddenSheet";
                hiddenSheet.Cells["A1"].PutValue("This is a hidden worksheet.");
                hiddenSheet.Cells["B1"].PutValue("Secret data");
                hiddenSheet.Cells["C1"].PutValue(3.14159);
                // Hide the worksheet
                hiddenSheet.IsVisible = false;

                // ------------------------------------------------------------
                // 2. Configure HTML export options to include hidden worksheets.
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportHiddenWorksheet = true,   // Include hidden worksheets in the export
                    ExportGridLines = true,
                    ExportRowColumnHeadings = true // Updated property (ExportHeadings is obsolete)
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(htmlOutputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 3. Export the workbook to an HTML file.
                // ------------------------------------------------------------
                workbook.Save(htmlOutputPath, htmlOptions);

                Console.WriteLine($"HTML export completed successfully. File saved to: {htmlOutputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while exporting the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
