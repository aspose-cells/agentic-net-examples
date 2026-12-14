// Title: Batch converting Excel .xlsx workbooks to HTML with grid lines and comments using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export multiple .xlsx workbooks to HTML with grid lines | Save a folder of Excel files as HTML including comments using Aspose.Cells | Batch process Excel workbooks to HTML preserving gridlines in .NET | Aspose.Cells HtmlSaveOptions ExportGridLines true for many files | How to generate HTML from several Excel files with comments using C#
// Tags: Aspose.Cells batch HTML conversion | HtmlSaveOptions enable grid lines | export Excel comments to HTML Aspose.Cells | process multiple .xlsx files C# | save workbook as HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The C# program scans an "InputWorkbooks" directory for all .xlsx files, loads each workbook with Aspose.Cells, configures HtmlSaveOptions to enable ExportGridLines and export the entire workbook (comments are exported by default), and saves each workbook as an .html file in an "HtmlOutputs" folder. It logs progress, handles individual file errors, and completes batch processing.
class Program
{
    static void Main()
    {
        try
        {
            // Define input and output directories relative to the executable location
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string inputFolder = Path.Combine(baseDir, "InputWorkbooks");
            string outputFolder = Path.Combine(baseDir, "HtmlOutputs");

            // Ensure the input directory exists
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder not found: \"{inputFolder}\".");
                return;
            }

            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Get all Excel workbook files in the input folder
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx");
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in \"{inputFolder}\".");
                return;
            }

            foreach (string workbookPath in workbookFiles)
            {
                try
                {
                    // Verify the workbook file exists before loading
                    if (!File.Exists(workbookPath))
                    {
                        Console.WriteLine($"File not found: \"{workbookPath}\". Skipping.");
                        continue;
                    }

                    Console.WriteLine($"Processing \"{Path.GetFileName(workbookPath)}\"...");

                    // Load the workbook using Aspose.Cells
                    Workbook workbook = new Workbook(workbookPath);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        ExportGridLines = true,               // Export grid lines
                        ExportActiveWorksheetOnly = false     // Export the whole workbook
                        // Note: Exporting comments is enabled by default in recent versions.
                    };

                    // Build the output HTML file path
                    string htmlFileName = Path.GetFileNameWithoutExtension(workbookPath) + ".html";
                    string htmlPath = Path.Combine(outputFolder, htmlFileName);

                    // Save the workbook as HTML using the configured options
                    workbook.Save(htmlPath, htmlOptions);

                    Console.WriteLine($"Successfully saved HTML to \"{htmlPath}\".");
                }
                catch (Exception ex)
                {
                    // Report any errors but continue processing the remaining files
                    Console.WriteLine($"Error processing \"{Path.GetFileName(workbookPath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors at the top level
            Console.WriteLine($"Fatal error: {ex.Message}");
        }
    }
}
