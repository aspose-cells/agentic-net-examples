// Title: Export Excel to HTML with Aspose.Cells in C# while excluding hidden rows
// Common Searches: C# Aspose.Cells export worksheet to HTML without hidden rows | How to skip hidden rows when saving an Excel workbook as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions hide rows in generated HTML example | Save Excel file as HTML and ignore hidden rows in .NET | ExportActiveWorksheetOnly HTML output without hidden rows Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions export hidden rows | C# export Excel to HTML omit hidden rows | Aspose.Cells generate HTML from workbook | Excel hidden row handling Aspose.Cells | ExportActiveWorksheetOnly HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlExport
{
    // This C# example demonstrates loading or creating an Excel workbook, configuring HtmlSaveOptions (including ExportActiveWorksheetOnly), and saving the workbook as HTML. Aspose.Cells automatically omits any rows marked as hidden, producing clean HTML markup without hidden data.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the input Excel file path.
                // Use the first command‑line argument if it exists and the file is present.
                string inputPath = args.Length > 0 && File.Exists(args[0]) ? args[0] : null;
                Workbook workbook;

                if (inputPath != null)
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook with hidden rows.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options.
                // ExportGridLines keeps grid lines visible; ExportActiveWorksheetOnly limits output to the active sheet.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,
                    ExportActiveWorksheetOnly = true
                };

                // Define output HTML file path.
                string outputHtmlPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedWorkbook.html");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as HTML. Hidden rows will be omitted automatically.
                Console.WriteLine($"Saving workbook to HTML file \"{outputHtmlPath}\" (hidden rows will be omitted)...");
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            try
            {
                // Initialize a new workbook.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate sample data.
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Charlie");
                cells["A5"].PutValue(4);
                cells["B5"].PutValue("Diana");

                // Hide the third data row (Excel row 3, zero‑based index 2).
                ws.Cells.HideRow(2);

                // Autofit rows for better appearance.
                ws.AutoFitRow(0, ws.Cells.MaxDataRow, 0, ws.Cells.MaxDataColumn);

                return wb;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
                throw;
            }
        }
    }
}
