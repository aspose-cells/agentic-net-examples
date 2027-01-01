// Title: Convert multiple XLS workbooks to individual HTML files with grid lines only on sheets that contain tables using Aspose.Cells for .NET (C#)
// Common Searches: C# batch convert all .xls files in a folder to separate HTML pages with Aspose.Cells | how to export grid lines only for worksheets that have tables using Aspose.Cells | save each worksheet of an Excel workbook as its own HTML file in .NET | remove invalid characters from worksheet names when generating HTML file names in C# | example of using HtmlSaveOptions ExportActiveWorksheetOnly in a loop
// Tags: batch xls to html conversion using Aspose.Cells | conditional ExportGridLines based on ListObjects | export each worksheet as separate html file | sanitize worksheet name for file system | HtmlSaveOptions ExportActiveWorksheetOnly usage

using System;
using System.IO;
using Aspose.Cells;

namespace BatchXlsToHtml
{
    // A C# console utility that takes an input folder of *.xls files and an output folder, creates the output directory if needed, and processes each workbook with Aspose.Cells. For every worksheet it checks for ListObjects (tables) and sets HtmlSaveOptions.ExportGridLines accordingly, exporting only the active worksheet. Each sheet is saved as an individual HTML file named with the original workbook name and a file‑system‑safe sheet name, using base64‑encoded images and a single CSS block.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: BatchXlsToHtml <input_folder> <output_folder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                    Console.WriteLine($"Created output folder \"{outputFolder}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating output folder: {ex.Message}");
                    return;
                }
            }

            string[] xlsFiles = Directory.GetFiles(inputFolder, "*.xls", SearchOption.TopDirectoryOnly);
            if (xlsFiles.Length == 0)
            {
                Console.WriteLine("No .xls files found in the input folder.");
                return;
            }

            foreach (string xlsPath in xlsFiles)
            {
                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(xlsPath)}\"...");

                    // Load the workbook (auto-detect format)
                    Workbook workbook = new Workbook(xlsPath);

                    // Iterate through each worksheet in the workbook
                    for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                    {
                        Worksheet sheet = workbook.Worksheets[wsIndex];

                        // Determine if the worksheet contains any tables (ListObjects)
                        bool containsTable = sheet.ListObjects != null && sheet.ListObjects.Count > 0;

                        // Configure HTML save options
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                        {
                            ExportActiveWorksheetOnly = true, // Export only the current worksheet
                            ExportGridLines = containsTable,   // Export grid lines only when a table exists
                            // Optional: make the HTML file name friendly
                            ExportWorksheetCSSSeparately = false,
                            ExportImagesAsBase64 = true
                        };

                        // Build output file name: originalname_sheetname.html
                        string safeSheetName = MakeFileSystemSafe(sheet.Name);
                        string outputFileName = $"{Path.GetFileNameWithoutExtension(xlsPath)}_{safeSheetName}.html";
                        string outputPath = Path.Combine(outputFolder, outputFileName);

                        // Save the single worksheet as HTML
                        workbook.Save(outputPath, htmlOptions);

                        Console.WriteLine($"  Saved worksheet \"{sheet.Name}\" to \"{outputFileName}\" (ExportGridLines={(containsTable ? "ON" : "OFF")})");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{Path.GetFileName(xlsPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }

        /// <summary>
        /// Replaces characters that are invalid in file system paths.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
