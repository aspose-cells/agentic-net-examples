// Title: C# program to batch convert Excel workbooks in a folder to HTML using Aspose.Cells with default HtmlSaveOptions and error logging
// Common Searches: how to convert all Excel files in a directory to HTML with Aspose.Cells in C# | C# batch processing of .xlsx files to HTML preserving folder hierarchy | Aspose.Cells example for recursive Excel to HTML conversion with error log | save Excel workbook as HTML using default HtmlSaveOptions and log failures | convert mixed Excel formats (.xls, .xlsx, .csv) to HTML in bulk with Aspose.Cells
// Tags: excel to html batch conversion aspocells c# | default HtmlSaveOptions usage aspocells | recursive directory processing aspocells | conversion error logging c# | preserve folder hierarchy html output aspocells

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // The C# utility scans a specified input folder (or the default "Input" subfolder), recursively finds all supported Excel files, and converts each workbook to HTML using Aspose.Cells with the default HtmlSaveOptions. It recreates the original directory structure in the output folder, writes successful conversions to the console, and logs any conversion errors with timestamps to a "conversion_errors.log" file in the output directory.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output folders.
            // If not supplied, default to "Input" and "Output" subfolders of the executable directory.
            string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(exeDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(exeDirectory, "Output");

            // Validate input folder.
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"[ERROR] Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists.
            Directory.CreateDirectory(outputFolder);

            // Path for the error log file.
            string logPath = Path.Combine(outputFolder, "conversion_errors.log");

            // Extensions that Aspose.Cells can open as spreadsheets.
            string[] excelExtensions = new[]
            {
                ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods", ".xml"
            };

            // Gather all files with supported extensions (recursive search).
            var files = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories)
                                 .Where(f => excelExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                 .ToList();

            Console.WriteLine($"[INFO] Found {files.Count} Excel file(s) to convert from \"{inputFolder}\".");

            using (StreamWriter logWriter = new StreamWriter(logPath, append: false))
            {
                foreach (string sourcePath in files)
                {
                    try
                    {
                        // Load the workbook.
                        using (Workbook workbook = new Workbook(sourcePath))
                        {
                            // Determine relative path to preserve folder hierarchy in the output folder.
                            string relativePath = Path.GetRelativePath(inputFolder, sourcePath);
                            string targetPath = Path.Combine(outputFolder, Path.ChangeExtension(relativePath, ".html"));

                            // Ensure the target directory exists.
                            Directory.CreateDirectory(Path.GetDirectoryName(targetPath));

                            // Use default HtmlSaveOptions.
                            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                            // Save as HTML.
                            workbook.Save(targetPath, htmlOptions);

                            Console.WriteLine($"[SUCCESS] Converted: \"{relativePath}\" → \"{targetPath}\"");
                        }
                    }
                    catch (Exception ex)
                    {
                        string errorMessage = $"[ERROR] Failed to convert \"{sourcePath}\": {ex.Message}";
                        Console.WriteLine(errorMessage);
                        logWriter.WriteLine($"{DateTime.UtcNow:u} {errorMessage}");
                    }
                }
            }

            Console.WriteLine($"[INFO] Batch conversion completed. Errors (if any) are logged to \"{logPath}\".");
        }
    }
}
