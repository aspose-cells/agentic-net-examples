// Title: Log conversion duration for each workbook during batch HTML export with Aspose.Cells for .NET
// Common Searches: how to record conversion time for each Excel file when converting to HTML with Aspose.Cells C# | C# batch process to convert multiple workbooks to HTML and write timing info to a log | measure performance of Aspose.Cells HTML save for a folder of Excel workbooks | log file with elapsed time for each workbook during Aspose.Cells HTML conversion | using Stopwatch to track Excel to HTML conversion speed in a .NET application
// Tags: batch Excel to HTML conversion timing Aspose.Cells | Aspose.Cells workbook conversion duration logging | C# Stopwatch for HTML save performance | conversion log file for Aspose.Cells batch processing | measure HTML export latency with Aspose.Cells

using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

namespace BatchHtmlConversion
{
    // The sample iterates over Excel files in a given folder, loads each workbook with Aspose.Cells, saves it as HTML using HtmlSaveOptions, measures the conversion time with a Stopwatch, and writes the file name, output path, and elapsed duration to a log file while handling errors and continuing the batch.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output directories.
            // You can change these paths as needed or pass them via command‑line arguments.
            string inputFolder = args.Length > 0 ? args[0] : "InputWorkbooks";
            string outputFolder = args.Length > 1 ? args[1] : "HtmlOutput";

            // Ensure the output directory exists.
            Directory.CreateDirectory(outputFolder);

            // Prepare a simple log file to capture durations and any errors.
            string logPath = Path.Combine(outputFolder, "ConversionLog.txt");
            using (StreamWriter logWriter = new StreamWriter(logPath, append: false))
            {
                logWriter.WriteLine($"Batch HTML conversion started at {DateTime.Now}");
                logWriter.WriteLine($"Input folder: {Path.GetFullPath(inputFolder)}");
                logWriter.WriteLine($"Output folder: {Path.GetFullPath(outputFolder)}");
                logWriter.WriteLine();

                // Get all supported workbook files in the input folder.
                string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
                if (workbookFiles.Length == 0)
                {
                    Console.WriteLine("No files found in the input folder.");
                    logWriter.WriteLine("No files found in the input folder.");
                    return;
                }

                foreach (string workbookPath in workbookFiles)
                {
                    // Filter by typical Excel extensions.
                    string extension = Path.GetExtension(workbookPath).ToLowerInvariant();
                    if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm" && extension != ".xlsb")
                    {
                        continue;
                    }

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(workbookPath);
                    string htmlOutputPath = Path.Combine(outputFolder, fileNameWithoutExt + ".html");

                    try
                    {
                        Console.WriteLine($"Processing \"{Path.GetFileName(workbookPath)}\" ...");
                        logWriter.WriteLine($"Processing \"{Path.GetFileName(workbookPath)}\" ...");

                        // Load the workbook.
                        Workbook workbook = new Workbook(workbookPath);

                        // Prepare HTML save options if you need custom settings.
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                        {
                            // Example: export grid lines; adjust as required.
                            ExportGridLines = true,
                            // Example: embed images as base64 to keep a single HTML file.
                            ExportImagesAsBase64 = true
                        };

                        // Measure conversion time.
                        Stopwatch sw = Stopwatch.StartNew();
                        workbook.Save(htmlOutputPath, htmlOptions);
                        sw.Stop();

                        string duration = sw.Elapsed.ToString(@"hh\:mm\:ss\.fff");
                        Console.WriteLine($"  Saved to \"{Path.GetFileName(htmlOutputPath)}\" in {duration}");
                        logWriter.WriteLine($"  Saved to \"{Path.GetFileName(htmlOutputPath)}\" in {duration}");
                    }
                    catch (Exception ex)
                    {
                        // Log the error but continue processing other files.
                        Console.WriteLine($"  ERROR: {ex.Message}");
                        logWriter.WriteLine($"  ERROR: {ex.Message}");
                        logWriter.WriteLine($"  StackTrace: {ex.StackTrace}");
                    }

                    logWriter.WriteLine(); // Blank line between entries.
                }

                logWriter.WriteLine($"Batch HTML conversion completed at {DateTime.Now}");
            }

            Console.WriteLine("Conversion finished. See log file for details: " + logPath);
        }
    }
}
