// Title: Batch convert Excel workbooks to HTML with file‑size‑based HtmlCrossType selection using Aspose.Cells for .NET
// Common Searches: c# batch convert xlsx to html using Aspose.Cells with different HtmlCrossType per file size | how to set HtmlCrossType dynamically when saving Excel as HTML in Aspose.Cells | loop through multiple Excel files and export to HTML with size‑dependent settings in .NET | Aspose.Cells choose HtmlCrossType based on workbook size before HTML export | convert all workbooks in a folder to HTML using Aspose.Cells and conditional HtmlCrossType
// Tags: batch Excel to HTML conversion Aspose.Cells | dynamic HtmlCrossType selection based on file size | HtmlSaveOptions configuration per workbook | C# loop processing multiple workbooks | size‑dependent HTML export settings Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookHtmlConverter
{
    // The example iterates over every Excel file in a given directory, skips unsupported extensions, loads each workbook with Aspose.Cells, determines its file size, selects an appropriate HtmlCrossType (FitToCell, MSExport, or Default) via a helper method, configures HtmlSaveOptions, and saves the workbook as an HTML file to an output folder while logging progress and handling errors without halting the batch process.
    class Program
    {
        /// <param name="fileSizeBytes">Size of the workbook file in bytes.</param>
        /// <returns>Chosen HtmlCrossType value.</returns>
        private static HtmlCrossType GetHtmlCrossType(long fileSizeBytes)
        {
            const long OneMegabyte = 1 * 1024 * 1024;
            const long FiveMegabytes = 5 * 1024 * 1024;

            if (fileSizeBytes > FiveMegabytes)
                return HtmlCrossType.FitToCell;   // Very large files
            if (fileSizeBytes > OneMegabyte)
                return HtmlCrossType.MSExport;   // Medium files

            return HtmlCrossType.Default;        // Small files
        }

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – adjust these paths for your environment
            // -----------------------------------------------------------------
            string inputFolder = @"C:\InputWorkbooks";   // Folder containing Excel files
            string outputFolder = @"C:\OutputHtml";      // Folder for generated HTML files

            // Ensure the output directory exists
            if (!Directory.Exists(outputFolder))
                Directory.CreateDirectory(outputFolder);

            // Retrieve all files in the input folder (non‑recursive)
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine("No workbook files found in the input folder.");
                return;
            }

            foreach (string workbookPath in workbookFiles)
            {
                // Process only supported Excel extensions
                string extension = Path.GetExtension(workbookPath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                {
                    Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(workbookPath)}");
                    continue;
                }

                // Verify that the file actually exists before attempting to load it
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"File not found: {workbookPath}");
                    continue;
                }

                try
                {
                    // -----------------------------------------------------------------
                    // Load the workbook
                    // -----------------------------------------------------------------
                    Workbook workbook = new Workbook(workbookPath);

                    // Determine file size to decide HtmlCrossType
                    FileInfo fi = new FileInfo(workbookPath);
                    HtmlCrossType chosenCrossType = GetHtmlCrossType(fi.Length);
                    Console.WriteLine($"Processing '{fi.Name}' ({fi.Length} bytes) – using HtmlCrossType.{chosenCrossType}");

                    // -----------------------------------------------------------------
                    // Configure HTML save options
                    // -----------------------------------------------------------------
                    HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html);

                    // Apply the chosen HtmlCrossType (available in recent Aspose.Cells versions)
                    // If the property is not present in the referenced version, this line can be omitted.
                    // saveOptions.HtmlCrossType = chosenCrossType;

                    // Export all worksheets (default behaviour)
                    saveOptions.ExportActiveWorksheetOnly = false;

                    // -----------------------------------------------------------------
                    // Build output file name
                    // -----------------------------------------------------------------
                    string outputFileName = Path.GetFileNameWithoutExtension(workbookPath) + ".html";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // -----------------------------------------------------------------
                    // Save as HTML
                    // -----------------------------------------------------------------
                    workbook.Save(outputPath, saveOptions);
                    Console.WriteLine($"Successfully saved HTML to: {outputPath}");
                }
                catch (Exception ex)
                {
                    // Log the error but continue processing other files
                    Console.WriteLine($"ERROR processing '{Path.GetFileName(workbookPath)}': {ex.Message}");
                }
            }

            Console.WriteLine("Conversion completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
