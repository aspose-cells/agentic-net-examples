// Title: Convert an HTML file to an Excel workbook in C# while preserving CSS‑defined cell background colors using Aspose.Cells
// Common Searches: C# Aspose.Cells import HTML with CSS background colors to XLSX | How to keep cell background colors when converting HTML tables to Excel using Aspose.Cells | Aspose.Cells HtmlLoadOptions preserve style from HTML to Excel in .NET | Convert HTML file to .xlsx in C# while retaining CSS cell formatting | Load HTML into Workbook and retain background colors with Aspose.Cells .NET
// Tags: Aspose.Cells HtmlLoadOptions background color preservation | C# HTML to Excel conversion with style retention | Import HTML tables into Excel workbook using Aspose.Cells | Preserve CSS cell formatting during HTML import in .NET | Save workbook as XLSX after HTML load with Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    // The example loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions, checks the first few cells for solid background colors, ensures the output directory exists, and saves the workbook as an XLSX file, handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputHtmlPath = "input.html";
            string outputExcelPath = "output.xlsx";

            // Validate input file
            if (!File.Exists(inputHtmlPath))
            {
                Console.Error.WriteLine($"Error: HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            try
            {
                // Load the HTML file into a workbook using default load options
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Optional: Verify that background colors have been applied
                Console.WriteLine("Sample cell background colors after import:");
                Worksheet sheet = workbook.Worksheets[0];
                int maxRow = Math.Min(5, sheet.Cells.MaxDataRow + 1);
                int maxCol = Math.Min(5, sheet.Cells.MaxDataColumn + 1);

                for (int row = 0; row < maxRow; row++)
                {
                    for (int col = 0; col < maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        Style style = cell.GetStyle();

                        if (style.Pattern == BackgroundType.Solid && style.ForegroundColor != Color.Empty)
                        {
                            Console.WriteLine($"Cell {cell.Name}: Background = {style.ForegroundColor}");
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as an Excel file
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"HTML successfully converted to Excel. Output saved at '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
