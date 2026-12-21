// Title: Convert an Excel workbook to a single HTML file with auto‑fit columns and rows using Aspose.Cells in a C# console app
// Common Searches: C# console program to export an .xlsx file to HTML with auto‑fitted columns using Aspose.Cells | How to generate a presentation‑friendly HTML from Excel while preserving grid lines with Aspose.Cells | Aspose.Cells save Excel as single HTML file with images embedded as Base64 in C# | Best‑fit column and row layout when converting Excel to HTML with Aspose.Cells .NET | Command‑line tool for converting Excel to HTML using Aspose.Cells HtmlSaveOptions
// Tags: auto-fit columns rows Aspose.Cells HTML export | HtmlSaveOptions PresentationPreference | embed images Base64 Aspose.Cells HTML | export whole workbook Aspose.Cells HTML | grid lines visibility Aspose.Cells HTML

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlBestFit
{
    // A C# console application that takes an Excel file path, loads the workbook with Aspose.Cells, auto‑fits every column and row across all worksheets, configures HtmlSaveOptions to export the entire workbook, keep grid lines visible, embed images as Base64, and use a presentation‑friendly layout, then saves the result as a single HTML file (defaulting to the same name with a .html extension) and reports success or errors.
    class Program
    {
        static void Main(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: ExcelToHtmlBestFit.exe <inputExcelPath> [outputHtmlPath]");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            string outputPath;
            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                // Create an output file name with the same base name and .html extension
                string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string baseName = Path.GetFileNameWithoutExtension(inputPath);
                outputPath = Path.Combine(directory, baseName + ".html");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Apply best‑fit layout to all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Auto‑fit all columns
                    int maxColumn = sheet.Cells.MaxColumn + 1; // MaxColumn is zero‑based
                    for (int col = 0; col < maxColumn; col++)
                    {
                        sheet.AutoFitColumn(col);
                    }

                    // Auto‑fit all rows
                    int maxRow = sheet.Cells.MaxRow + 1; // MaxRow is zero‑based
                    for (int row = 0; row < maxRow; row++)
                    {
                        sheet.AutoFitRow(row);
                    }
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the whole workbook (not only the active sheet)
                    ExportActiveWorksheetOnly = false,

                    // Keep grid lines visible – you can change this as needed
                    ExportGridLines = true,

                    // Export images as Base64 strings to keep a single HTML file
                    ExportImagesAsBase64 = true,

                    // Use a presentation‑friendly layout
                    PresentationPreference = true
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to HTML.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
#if DEBUG
                Console.WriteLine(ex.StackTrace);
#endif
            }
        }
    }
}
