// Title: Convert a folder of XLSX workbooks to compact HTML with Aspose.Cells for C# while removing unused styles
// Common Searches: C# code to batch convert all .xlsx files in a directory to HTML using Aspose.Cells | How to remove unused workbook styles when exporting Excel to HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions settings for minimal HTML output in .NET | Save multiple Excel files as HTML with embedded Base64 images using Aspose.Cells | Command‑line utility for converting a folder of Excel files to compact HTML in C#
// Tags: batch convert xlsx to html Aspose.Cells C# | remove unused workbook styles Aspose.Cells | compact html export options Aspose.Cells | embed images as base64 Aspose.Cells HTML | process excel files in folder C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // A C# console program that scans an input folder for .xlsx files, loads each workbook with Aspose.Cells, calls RemoveUnusedStyles, configures HtmlSaveOptions to produce a small HTML file (no gridlines, no headings, UTF‑8, Base64‑encoded images, default Arial font), and saves the results to a specified output directory.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: BatchExcelToHtml <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            // Ensure the output folder exists.
            Directory.CreateDirectory(outputFolder);

            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No .xlsx files found in the specified input folder.");
                return;
            }

            Console.WriteLine($"Found {excelFiles.Length} .xlsx file(s). Processing...");

            foreach (string excelPath in excelFiles)
            {
                try
                {
                    // Verify the file exists before loading.
                    if (!File.Exists(excelPath))
                    {
                        Console.WriteLine($"Warning: File \"{excelPath}\" not found. Skipping.");
                        continue;
                    }

                    // Load the workbook.
                    Workbook workbook = new Workbook(excelPath);

                    // Remove any styles that are not used by cells.
                    workbook.RemoveUnusedStyles();

                    // Configure HTML save options to produce a compact output.
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        ExportActiveWorksheetOnly = false,   // Export the whole workbook.
                        ExportGridLines = false,            // Omit grid lines to reduce size.
                        ExportHeadings = false,             // Omit row/column headings.
                        Encoding = Encoding.UTF8,           // Use UTF‑8 encoding.
                        ExportImagesAsBase64 = true,       // Embed images as Base64.
                        DefaultFontName = "Arial"           // Default font to avoid font bloat.
                    };

                    // Determine output HTML file path.
                    string htmlFileName = Path.GetFileNameWithoutExtension(excelPath) + ".html";
                    string htmlPath = Path.Combine(outputFolder, htmlFileName);

                    // Save the workbook as HTML using the configured options.
                    workbook.Save(htmlPath, htmlOptions);

                    Console.WriteLine($"Successfully processed \"{Path.GetFileName(excelPath)}\" → \"{htmlFileName}\"");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(excelPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
