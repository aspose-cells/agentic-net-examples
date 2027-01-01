// Title: Batch convert Excel workbooks to HTML with conditional formatting, gridlines, and Base64 images using Aspose.Cells for .NET
// Common Searches: how to convert all Excel files in a folder to HTML with Aspose.Cells C# preserving conditional formatting | Aspose.Cells C# batch export .xlsx to HTML with gridlines and embedded images | C# program to process multiple workbooks and save as HTML using HtmlSaveOptions | convert .xlsm files to HTML with conditional formatting using Aspose.Cells .NET | command line tool for bulk Excel to HTML conversion Aspose.Cells
// Tags: Aspose.Cells batch Excel to HTML conversion | HtmlSaveOptions ExportGridLines C# | ExportConditionalFormatting Aspose.Cells HTML | embed images as Base64 in HTML output | process workbooks in directory C# | convert .xls .xlsx .xlsm to HTML .NET

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // A C# console application that takes a folder path, creates an "HtmlOutput" subfolder, and iterates over *.xls, *.xlsx, and *.xlsm files. For each workbook it loads the file with Aspose.Cells, configures HtmlSaveOptions to export gridlines and embed images as Base64 (conditional formatting is exported by default), saves the result as an .html file in the output folder, and reports the number of successful and failed conversions.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: BatchExcelToHtml <InputFolderPath>");
                return;
            }

            string inputFolder = args[0];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: The folder \"{inputFolder}\" does not exist.");
                return;
            }

            // Prepare output folder
            string outputFolder = Path.Combine(inputFolder, "HtmlOutput");
            Directory.CreateDirectory(outputFolder);

            // Supported Excel extensions
            string[] extensions = new[] { "*.xls", "*.xlsx", "*.xlsm" };
            int processedCount = 0;
            int errorCount = 0;

            foreach (string ext in extensions)
            {
                foreach (string filePath in Directory.GetFiles(inputFolder, ext, SearchOption.TopDirectoryOnly))
                {
                    // Ensure the file still exists before processing
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"Skipped missing file: {filePath}");
                        continue;
                    }

                    try
                    {
                        Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                        // Load workbook
                        Workbook workbook = new Workbook(filePath);

                        // Configure HTML save options
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                        {
                            ExportGridLines = true,
                            ExportImagesAsBase64 = true
                            // Conditional formatting is exported by default in recent versions
                        };

                        // Determine output file name
                        string htmlFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                        string htmlFilePath = Path.Combine(outputFolder, htmlFileName);

                        // Save as HTML
                        workbook.Save(htmlFilePath, htmlOptions);

                        Console.WriteLine($"Saved HTML to \"{htmlFilePath}\".");
                        processedCount++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to convert \"{Path.GetFileName(filePath)}\": {ex.Message}");
                        errorCount++;
                    }
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch conversion completed. Successfully processed: {processedCount}, Errors: {errorCount}");
            Console.WriteLine($"HTML files are located in: {outputFolder}");
        }
    }
}
