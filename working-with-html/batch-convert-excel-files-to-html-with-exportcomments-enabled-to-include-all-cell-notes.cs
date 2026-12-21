// Title: Batch convert Excel workbooks to HTML with grid lines and embedded images using Aspose.Cells for .NET (ExportComments not available)
// Common Searches: asp.net convert all excel files in a folder to html with Aspose.Cells | c# bulk export of Excel worksheets to HTML including cell notes using Aspose.Cells | how to enable ExportComments in Aspose.Cells HtmlSaveOptions for batch conversion | save multiple .xlsx files as HTML with grid lines and base64 images in C# | Aspose.Cells HTML conversion of a directory of workbooks preserving comments
// Tags: batch excel to html conversion Aspose.Cells | HtmlSaveOptions ExportGridLines C# | embed images as base64 Aspose.Cells HTML | process multiple workbooks from directory C# | cell comments export limitation Aspose.Cells HTML

using System;
using System.IO;
using Aspose.Cells;

// The C# program validates a source folder, creates a destination folder, and iterates over Excel files (xls, xlsx, xlsm, xlsb, ods) in the source directory. For each workbook it loads the file with Aspose.Cells, configures HtmlSaveOptions to export grid lines and embed images as Base64, notes that the ExportComments property is not supported in the current version, and saves the workbook as an HTML file in the destination folder, logging successes and errors and reporting the total number of processed files.
class Program
{
    static void Main(string[] args)
    {
        // Validate source directory.
        string sourceDir;
        if (args.Length > 0 && Directory.Exists(args[0]))
        {
            sourceDir = args[0];
        }
        else
        {
            Console.WriteLine("Please provide a valid source directory path as the first argument.");
            return;
        }

        // Determine/create destination directory.
        string destDir;
        if (args.Length > 1)
        {
            destDir = args[1];
            if (!Directory.Exists(destDir))
            {
                try
                {
                    Directory.CreateDirectory(destDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create destination directory '{destDir}': {ex.Message}");
                    return;
                }
            }
        }
        else
        {
            destDir = Path.Combine(sourceDir, "HtmlOutput");
            try
            {
                Directory.CreateDirectory(destDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create default destination directory '{destDir}': {ex.Message}");
                return;
            }
        }

        // Supported Excel extensions.
        string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };

        // Get Excel files (non‑recursive).
        string[] excelFiles = Directory.GetFiles(sourceDir, "*.*", SearchOption.TopDirectoryOnly);
        int processedCount = 0;

        foreach (string filePath in excelFiles)
        {
            if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                continue; // Skip non‑Excel files.

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                continue;
            }

            try
            {
                // Load workbook.
                Workbook workbook = new Workbook(filePath);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,          // Keep grid lines for readability.
                    ExportImagesAsBase64 = true      // Embed images directly.
                    // Note: ExportComments property is not available in this version of Aspose.Cells.
                };

                // Build output HTML file path.
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                string htmlFilePath = Path.Combine(destDir, fileNameWithoutExt + ".html");

                // Save as HTML.
                workbook.Save(htmlFilePath, htmlOptions);

                Console.WriteLine($"Successfully converted '{Path.GetFileName(filePath)}' to HTML.");
                processedCount++;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
            }
        }

        Console.WriteLine($"Batch conversion completed. {processedCount} file(s) processed.");
    }
}
