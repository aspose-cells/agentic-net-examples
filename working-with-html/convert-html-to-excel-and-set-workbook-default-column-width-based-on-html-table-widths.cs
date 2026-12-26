using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source HTML file.
        ///   2. Path where the resulting Excel file will be saved.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: HtmlToExcelConverter <input.html> <output.xlsx>");
                    return;
                }

                string htmlPath = args[0];
                string excelPath = args[1];

                // Verify input HTML file exists
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                    return;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML file into a workbook.
                Workbook workbook;
                try
                {
                    HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                    workbook = new Workbook(htmlPath, loadOptions);
                    Console.WriteLine("HTML file loaded successfully.");
                }
                catch (Exception loadEx)
                {
                    Console.WriteLine("Failed to load HTML file:");
                    Console.WriteLine(loadEx.Message);
                    return;
                }

                // Adjust column widths for each worksheet based on the widest column.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    double maxColumnWidth = 0.0;
                    int lastColumn = sheet.Cells.MaxColumn; // Index of the last used column (0‑based)

                    // Determine the maximum column width in the sheet
                    for (int col = 0; col <= lastColumn; col++)
                    {
                        double colWidth = sheet.Cells.GetColumnWidth(col);
                        if (colWidth > maxColumnWidth)
                        {
                            maxColumnWidth = colWidth;
                        }
                    }

                    if (maxColumnWidth > 0)
                    {
                        // Apply the maximum width to all used columns
                        for (int col = 0; col <= lastColumn; col++)
                        {
                            sheet.Cells.SetColumnWidth(col, maxColumnWidth);
                        }

                        Console.WriteLine($"Worksheet '{sheet.Name}': column widths set to {maxColumnWidth} characters.");
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet '{sheet.Name}' is empty; column widths unchanged.");
                    }
                }

                // Save the workbook as an Excel file.
                try
                {
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{excelPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}