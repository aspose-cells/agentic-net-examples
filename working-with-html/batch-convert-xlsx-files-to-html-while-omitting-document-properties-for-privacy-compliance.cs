// Title: Batch convert multiple XLSX workbooks to HTML with Aspose.Cells for .NET while stripping document properties
// Common Searches: C# batch convert all .xlsx files in a folder to HTML using Aspose.Cells | How to remove Excel document properties when exporting to HTML with Aspose.Cells | Aspose.Cells export workbook to HTML without metadata in .NET | Convert several Excel files to HTML and embed images as Base64 with Aspose.Cells | Privacy‑compliant Excel to HTML conversion using Aspose.Cells C#
// Tags: Aspose.Cells batch XLSX to HTML conversion | HtmlSaveOptions ExportDocumentProperties false | clear workbook document properties Aspose.Cells | embed images as Base64 Aspose.Cells HTML export | C# iterate folder Excel files Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace BatchXlsxToHtml
{
    // The C# program scans a given input directory for .xlsx files, loads each workbook with Aspose.Cells, clears both built‑in and custom document properties, and saves the workbook as an HTML file in an output directory. HtmlSaveOptions are configured to omit document properties and embed images as Base64, providing a privacy‑compliant batch conversion from Excel to HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputDir;
            string outputDir;

            if (args.Length >= 2)
            {
                inputDir = args[0];
                outputDir = args[1];
            }
            else
            {
                Console.WriteLine("Usage: BatchXlsxToHtml <input_folder> <output_folder>");
                Console.WriteLine("No arguments supplied – using default folders \"InputXlsx\" and \"OutputHtml\" in the current directory.");
                inputDir = Path.Combine(Directory.GetCurrentDirectory(), "InputXlsx");
                outputDir = Path.Combine(Directory.GetCurrentDirectory(), "OutputHtml");
            }

            // Validate input directory
            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Get all .xlsx files (case‑insensitive)
            string[] xlsxFiles = Directory.GetFiles(inputDir, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in {inputDir}");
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

                    // Load workbook
                    Workbook workbook = new Workbook(xlsxPath);

                    // Remove/blank out document properties for privacy compliance
                    ClearDocumentProperties(workbook);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        ExportDocumentProperties = false, // omit document properties in HTML
                        ExportImagesAsBase64 = true       // embed images as Base64
                    };

                    // Build output file path
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(xlsxPath);
                    string htmlPath = Path.Combine(outputDir, fileNameWithoutExt + ".html");

                    // Save as HTML
                    workbook.Save(htmlPath, htmlOptions);

                    Console.WriteLine($"Successfully converted: {Path.GetFileName(xlsxPath)} → {Path.GetFileName(htmlPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error converting \"{Path.GetFileName(xlsxPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }

        /// <param name="workbook">The workbook whose properties should be cleared.</param>
        private static void ClearDocumentProperties(Workbook workbook)
        {
            if (workbook == null) return;

            // Clear built‑in properties
            var builtInProps = workbook.BuiltInDocumentProperties;
            foreach (var prop in builtInProps)
            {
                prop.Value = string.Empty;
            }

            // Clear custom properties
            workbook.CustomDocumentProperties.Clear();
        }
    }
}
