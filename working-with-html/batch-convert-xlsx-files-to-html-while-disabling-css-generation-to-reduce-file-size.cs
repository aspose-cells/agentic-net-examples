// Title: Batch convert multiple XLSX workbooks to lightweight HTML with Aspose.Cells for .NET (active worksheet only, no base64 images)
// Common Searches: c# batch convert all xlsx files in a directory to html using Aspose.Cells | aspnet save excel workbook as html without embedding images as base64 | aspose.cells HtmlSaveOptions export only active worksheet example | how to reduce html file size when converting excel to html in c# | command‑line tool for converting xlsx to html with Aspose.Cells
// Tags: Aspose.Cells batch xlsx to html conversion | Aspose.Cells HtmlSaveOptions export active worksheet | Aspose.Cells disable base64 image embedding | Aspose.Cells minimize html output size | C# command line excel to html conversion

using System;
using System.IO;
using Aspose.Cells;

namespace BatchXlsxToHtml
{
    // This C# console application scans a specified input folder for .xlsx files, loads each workbook with Aspose.Cells, and saves it as an HTML file in an output folder. HtmlSaveOptions are configured to export only the active worksheet and to store images as separate files instead of embedding them as base64, resulting in smaller, more lightweight HTML output suitable for batch processing.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchXlsxToHtml <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Get all .xlsx files in the input folder (non‑recursive)
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s). Starting conversion...");

            foreach (string xlsxPath in xlsxFiles)
            {
                try
                {
                    // Verify the file exists before loading
                    if (!File.Exists(xlsxPath))
                    {
                        Console.WriteLine($"File not found: {xlsxPath}");
                        continue;
                    }

                    // Load the workbook
                    Workbook workbook = new Workbook(xlsxPath);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Export only the active worksheet to keep output small
                        ExportActiveWorksheetOnly = true,

                        // Do not embed images as base64 (they will be saved as separate files)
                        ExportImagesAsBase64 = false
                    };

                    // Determine output HTML file name
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(xlsxPath);
                    string htmlPath = Path.Combine(outputFolder, fileNameWithoutExt + ".html");

                    // Save as HTML
                    workbook.Save(htmlPath, htmlOptions);

                    Console.WriteLine($"Converted: {Path.GetFileName(xlsxPath)} -> {Path.GetFileName(htmlPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error converting '{Path.GetFileName(xlsxPath)}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}
