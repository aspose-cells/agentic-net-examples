// Title: Batch convert multiple Excel workbooks to HTML with RemoveUnusedStyles and ExportGridLines while measuring save performance in C# using Aspose.Cells
// Common Searches: C# Aspose.Cells batch convert .xlsx files to HTML with unused style removal | How to enable grid lines when saving Excel to HTML using Aspose.Cells | Measure time difference between default and custom HtmlSaveOptions in Aspose.Cells | Impact of RemoveUnusedStyles on HTML export performance with Aspose.Cells | Save several workbooks to HTML and compare processing time using Aspose.Cells
// Tags: batch html conversion aspose.cells | removeunusedstyles aspose.cells | exportgridlines htmlsaveoptions | save performance comparison aspose.cells | excel to html c# aspose.cells

using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

namespace BatchWorkbookProcessing
{
    // The C# program scans a folder for .xlsx files, creates separate output directories, and processes each workbook twice: once with default HTML save settings and once after calling RemoveUnusedStyles and enabling ExportGridLines via HtmlSaveOptions. It records the elapsed milliseconds for each save using Stopwatch, prints a comparison table (default, custom, difference), and writes the resulting HTML files to the respective folders.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder containing the workbooks.
            // If a folder path is supplied as the first argument, use it; otherwise use a default relative path.
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(Directory.GetCurrentDirectory(), "InputWorkbooks");
            string outputFolderDefault = Path.Combine(Directory.GetCurrentDirectory(), "Output_Default");
            string outputFolderCustom = Path.Combine(Directory.GetCurrentDirectory(), "Output_Custom");

            // Ensure output directories exist.
            Directory.CreateDirectory(outputFolderDefault);
            Directory.CreateDirectory(outputFolderCustom);

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputFolder}");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Length} workbook(s) in \"{inputFolder}\".");
            Console.WriteLine();

            // Header for results
            Console.WriteLine("{0,-30} {1,15} {2,15} {3,15}", "Workbook", "Default (ms)", "Custom (ms)", "Diff (ms)");
            Console.WriteLine(new string('-', 80));

            foreach (string filePath in workbookFiles)
            {
                string fileName = Path.GetFileNameWithoutExtension(filePath);

                // Verify the file exists before attempting to load it.
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    // ---------- Default processing ----------
                    Workbook wbDefault = new Workbook(filePath);
                    string defaultOutputPath = Path.Combine(outputFolderDefault, $"{fileName}_default.html");

                    Stopwatch swDefault = Stopwatch.StartNew();
                    // Save to HTML with default options (ExportGridLines = false, styles unchanged)
                    wbDefault.Save(defaultOutputPath, SaveFormat.Html);
                    swDefault.Stop();
                    long defaultMs = swDefault.ElapsedMilliseconds;

                    // ---------- Custom processing ----------
                    // Reload workbook to start from a clean state
                    Workbook wbCustom = new Workbook(filePath);
                    string customOutputPath = Path.Combine(outputFolderCustom, $"{fileName}_custom.html");

                    // Remove unused styles
                    wbCustom.RemoveUnusedStyles();

                    // Configure HtmlSaveOptions to export grid lines
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        ExportGridLines = true
                    };

                    Stopwatch swCustom = Stopwatch.StartNew();
                    wbCustom.Save(customOutputPath, htmlOptions);
                    swCustom.Stop();
                    long customMs = swCustom.ElapsedMilliseconds;

                    // Output the timing comparison
                    long diff = customMs - defaultMs;
                    Console.WriteLine("{0,-30} {1,15} {2,15} {3,15}", fileName, defaultMs, customMs, diff);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing \"{fileName}\": {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("Processing completed.");
            Console.WriteLine($"Default HTML files are saved in: {outputFolderDefault}");
            Console.WriteLine($"Custom HTML files (unused styles removed, grid lines exported) are saved in: {outputFolderCustom}");
        }
    }
}
