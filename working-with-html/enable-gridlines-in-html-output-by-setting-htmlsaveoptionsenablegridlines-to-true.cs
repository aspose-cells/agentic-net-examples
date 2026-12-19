// Title: Enable gridlines when exporting an Excel workbook to HTML using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to HTML with gridlines visible | how to set ExportGridLines true in HtmlSaveOptions Aspose.Cells | show Excel cell borders in HTML output using Aspose.Cells .NET | C# code example for enabling gridlines in HTML saved from a workbook | Aspose.Cells HTML export options to include gridlines
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | C# Aspose.Cells HTML export with gridlines | enable gridlines in HTML output Aspose.Cells | Excel to HTML conversion visible gridlines | HTML export options Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace EnableGridlinesHtmlExport
{
    // The C# program loads an existing workbook or creates a sample one, configures HtmlSaveOptions.ExportGridLines = true, and saves the workbook as HTML so that the Excel gridlines are displayed in the generated page.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change this path to point to an existing file
            // or leave it empty to let the program create a sample workbook.
            string sourceExcelPath = "SampleData.xlsx";

            // Path for the generated HTML file.
            string outputHtmlPath = "WorkbookWithGridlines.html";

            try
            {
                Workbook workbook;

                // Load an existing workbook if the file exists; otherwise create a new one with sample data.
                if (File.Exists(sourceExcelPath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourceExcelPath}\"...");
                    workbook = new Workbook(sourceExcelPath);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourceExcelPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options to enable gridlines.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // The property name in recent Aspose.Cells versions is ExportGridLines.
                    // Some older documentation refers to EnableGridlines – both achieve the same result.
                    ExportGridLines = true
                };

                // Save the workbook as HTML with gridlines visible.
                Console.WriteLine($"Saving HTML to \"{outputHtmlPath}\" with gridlines enabled...");
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");

            // Sample data rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(0.5);

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(15);
            cells["C3"].PutValue(0.3);

            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(20);
            cells["C4"].PutValue(0.8);

            // Add a total formula
            cells["A5"].PutValue("Total");
            cells["B5"].Formula = "SUM(B2:B4)";
            cells["C5"].Formula = "SUM(C2:C4)";

            // Calculate formulas so that values are stored
            wb.CalculateFormula();

            return wb;
        }
    }
}
