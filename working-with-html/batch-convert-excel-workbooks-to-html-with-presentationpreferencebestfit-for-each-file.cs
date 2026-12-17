// Title: C# batch conversion of Excel workbooks to HTML using Aspose.Cells with PresentationPreference = BestFit
// Common Searches: C# code to convert all Excel files in a folder to HTML with Aspose.Cells | How to set PresentationPreference to BestFit when saving Excel as HTML in Aspose.Cells | Batch process multiple .xlsx files to HTML using Aspose.Cells library | Aspose.Cells HtmlSaveOptions PresentationPreference example for C# | Convert Excel workbooks to responsive HTML in a .NET console application
// Tags: Aspose.Cells batch Excel to HTML conversion | HtmlSaveOptions PresentationPreference BestFit C# | C# console app folder processing Excel files | Excel to HTML conversion Aspose.Cells .NET | automated workbook to HTML generation

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // The program scans a given input directory for Excel workbooks (.xlsx, .xls, .xlsm, .xlsb), loads each workbook with Aspose.Cells, applies HtmlSaveOptions with PresentationPreference set to BestFit, and saves the result as an HTML file in an output directory, handling folder creation and conversion errors.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – path to the folder containing source Excel files.
        /// args[1] (optional) – path to the folder where HTML files will be written.
        /// If omitted, defaults are "./input" and "./output" relative to the executable.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output directories
                string inputFolder = args.Length > 0
                    ? args[0]
                    : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input");
                string outputFolder = args.Length > 1
                    ? args[1]
                    : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output");

                Console.WriteLine($"Input folder : {inputFolder}");
                Console.WriteLine($"Output folder: {outputFolder}");

                // Validate input folder
                if (!Directory.Exists(inputFolder))
                {
                    Console.Error.WriteLine($"Error: Input folder does not exist – {inputFolder}");
                    return;
                }

                // Ensure output folder exists
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error: Unable to create output folder – {outputFolder}");
                    Console.Error.WriteLine(ex.Message);
                    return;
                }

                // Gather all Excel files (supporting common extensions)
                string[] excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
                int processedCount = 0;

                foreach (string filePath in excelFiles)
                {
                    string extension = Path.GetExtension(filePath).ToLowerInvariant();
                    if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm" && extension != ".xlsb")
                    {
                        // Skip non‑Excel files
                        continue;
                    }

                    // Ensure the file actually exists before attempting to load
                    if (!File.Exists(filePath))
                    {
                        Console.Error.WriteLine($"Warning: File not found – {filePath}");
                        continue;
                    }

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                    string htmlOutputPath = Path.Combine(outputFolder, fileNameWithoutExt + ".html");

                    try
                    {
                        // Load the workbook
                        Workbook workbook = new Workbook(filePath);

                        // Configure HTML save options for better presentation
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                        {
                            // When true, Aspose.Cells attempts to produce a more visually faithful HTML output.
                            PresentationPreference = true
                        };

                        // Save as HTML
                        workbook.Save(htmlOutputPath, htmlOptions);
                        Console.WriteLine($"Successfully converted: {Path.GetFileName(filePath)} → {Path.GetFileName(htmlOutputPath)}");
                        processedCount++;
                    }
                    catch (Exception ex)
                    {
                        // Report conversion failures clearly.
                        Console.Error.WriteLine($"Failed to convert '{Path.GetFileName(filePath)}': {ex.Message}");
                    }
                }

                Console.WriteLine($"Batch conversion completed. {processedCount} file(s) processed.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors that may occur outside the per‑file processing loop.
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
