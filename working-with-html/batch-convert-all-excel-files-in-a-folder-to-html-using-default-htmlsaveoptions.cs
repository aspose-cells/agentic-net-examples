// Title: Batch convert Excel workbooks in a folder to HTML files using Aspose.Cells for .NET (C#)
// Common Searches: c# program to convert every .xlsx in a directory to HTML with Aspose.Cells | how to use Aspose.Cells HtmlSaveOptions for batch Excel to HTML conversion | convert multiple Excel workbooks to HTML files in one folder using Aspose.Cells .NET | Aspose.Cells example for processing all Excel files in a folder and saving as HTML | default HtmlSaveOptions usage for folder-wide Excel to HTML conversion in C#
// Tags: batch Excel to HTML conversion Aspose.Cells C# | HtmlSaveOptions default usage Aspose.Cells | process folder of .xls .xlsx files Aspose.Cells | export multiple workbooks to HTML programmatically | Aspose.Cells convert workbook to HTML

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

// This C# console app scans a specified directory (or the current folder), creates an "HtmlOutput" subfolder, finds all .xls, .xlsx, .xlsm, and .xlsb files, loads each workbook with Aspose.Cells, and saves it as an HTML file using the default HtmlSaveOptions, while logging successes and any conversion errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine the folder that contains the Excel files.
        // If a path is supplied as the first argument it is used, otherwise the current directory is used.
        string sourceFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

        // Determine where the HTML files will be written.
        // If a second argument is supplied it is used, otherwise a sub‑folder named "HtmlOutput" is created.
        string outputFolder = args.Length > 1 ? args[1] : Path.Combine(sourceFolder, "HtmlOutput");

        if (!Directory.Exists(sourceFolder))
        {
            Console.WriteLine($"Error: Source folder does not exist -> {sourceFolder}");
            return;
        }

        // Ensure the output directory exists.
        Directory.CreateDirectory(outputFolder);

        // Collect all Excel files (common extensions) from the source folder (non‑recursive).
        string[] extensions = new[] { "*.xls", "*.xlsx", "*.xlsm", "*.xlsb" };
        List<string> excelFiles = new List<string>();
        foreach (string ext in extensions)
        {
            excelFiles.AddRange(Directory.GetFiles(sourceFolder, ext, SearchOption.TopDirectoryOnly));
        }

        if (excelFiles.Count == 0)
        {
            Console.WriteLine($"No Excel files found in folder: {sourceFolder}");
            return;
        }

        Console.WriteLine($"Found {excelFiles.Count} Excel file(s). Starting conversion to HTML...");

        foreach (string excelPath in excelFiles)
        {
            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(excelPath);

                // Build the output HTML file name (same base name, .html extension).
                string baseName = Path.GetFileNameWithoutExtension(excelPath);
                string htmlPath = Path.Combine(outputFolder, baseName + ".html");

                // Use the default HtmlSaveOptions (no custom settings).
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Save the workbook as HTML.
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine($"Converted: {Path.GetFileName(excelPath)} → {Path.GetFileName(htmlPath)}");
            }
            catch (Exception ex)
            {
                // Report any failure but continue processing the remaining files.
                Console.WriteLine($"Failed to convert '{excelPath}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch conversion completed.");
    }
}
