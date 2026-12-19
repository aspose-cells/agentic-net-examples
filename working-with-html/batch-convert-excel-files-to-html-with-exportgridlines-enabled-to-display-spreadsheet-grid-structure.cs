// Title: C# batch conversion of Excel (xls, xlsx, xlsm, csv) files to HTML with gridlines using Aspose.Cells
// Common Searches: C# code to convert all Excel files in a folder to HTML with gridlines using Aspose.Cells | How to enable ExportGridLines when saving multiple workbooks to HTML with Aspose.Cells | Batch process Excel and CSV files to HTML with embedded Base64 images in a .NET console application | Aspose.Cells command‑line example for converting a directory of spreadsheets to HTML | Convert CSV and Excel workbooks to HTML while preserving spreadsheet grid structure in C#
// Tags: htmlsaveoptions exportgridlines usage | aspocells batch workbook conversion | c# console app convert spreadsheets to html | base64 image embedding aspocells html | process xls xlsx csv to html aspocells

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // A .NET console program that scans a specified input folder for Excel and CSV files, loads each workbook with Aspose.Cells, sets HtmlSaveOptions to export gridlines and embed images as Base64, and saves the result as an HTML file in an output folder, handling command‑line paths, folder creation, and error logging.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // Use command‑line arguments if supplied; otherwise default to "Input" and "Output" folders beside the executable.
            string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(exeDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(exeDirectory, "Output");

            Console.WriteLine($"Input folder : {inputFolder}");
            Console.WriteLine($"Output folder: {outputFolder}");

            // Validate input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            if (!Directory.Exists(outputFolder))
                Directory.CreateDirectory(outputFolder);

            // Get all Excel files (xls, xlsx, xlsm, csv) in the input folder (non‑recursive)
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in excelFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xls" && extension != ".xlsx" && extension != ".xlsm" && extension != ".csv")
                {
                    // Skip non‑Excel files
                    continue;
                }

                // Verify the file actually exists before attempting to load it
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Configure HTML save options with gridlines enabled
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        ExportGridLines = true,
                        ExportImagesAsBase64 = true
                    };

                    // Build output file name
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Save as HTML
                    workbook.Save(outputPath, htmlOptions);

                    Console.WriteLine($"Saved HTML: {outputFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{filePath}'. Exception: {ex.Message}");
                }
            }

            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) converted.");
        }
    }
}
