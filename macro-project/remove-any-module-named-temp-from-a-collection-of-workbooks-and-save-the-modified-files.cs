// Title: Delete the 'Temp' VBA module from a batch of Excel workbooks using Aspose.Cells for .NET
// Common Searches: C# code to remove a specific VBA module from all .xlsm files with Aspose.Cells | how to batch delete a VBA module named Temp in Excel workbooks using Aspose.Cells .NET | Aspose.Cells remove VBA module programmatically from multiple workbooks | automate removal of unwanted VBA modules from macro‑enabled Excel files in C#
// Tags: Aspose.Cells remove VBA module from macro‑enabled Excel files | C# batch processing of .xlsm workbooks with VBA cleanup | programmatic deletion of specific VBA modules using Aspose.Cells API | iterate and remove VBA modules safely in Aspose.Cells | preserve original workbook format after VBA module removal

using System;
using System.IO;
using Aspose.Cells;

namespace RemoveTempVbaModules
{
    // The C# utility scans an Input folder for Excel workbooks (.xlsx, .xls, .xlsm, .xlsb), loads each file with Aspose.Cells, checks for a VBA project, iterates the modules in reverse order, deletes any module named 'Temp' (case‑insensitive), and saves the updated workbook to an Output folder while preserving the original file format and logging progress.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the folder that contains the workbooks.
            // You can change this path as needed or pass it via command‑line arguments.
            string inputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Input");
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Output");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure the output folder exists.
            Directory.CreateDirectory(outputFolder);

            // Process all Excel files (including macro‑enabled files) in the input folder.
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in excelFiles)
            {
                // Filter by known Excel extensions.
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm" && ext != ".xlsb")
                {
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // If the workbook contains VBA project, attempt to remove the "Temp" module.
                    if (workbook.HasMacro && workbook.VbaProject != null && workbook.VbaProject.Modules != null)
                    {
                        var modules = workbook.VbaProject.Modules;
                        bool removedAny = false;

                        // Iterate backwards so removal does not affect the index of remaining items.
                        for (int i = modules.Count - 1; i >= 0; i--)
                        {
                            var module = modules[i];
                            if (string.Equals(module.Name, "Temp", StringComparison.OrdinalIgnoreCase))
                            {
                                modules.RemoveAt(i);
                                removedAny = true;
                                Console.WriteLine($"  Removed VBA module named 'Temp' (index {i}).");
                            }
                        }

                        if (!removedAny)
                        {
                            Console.WriteLine("  No VBA module named 'Temp' found.");
                        }
                    }
                    else
                    {
                        Console.WriteLine("  Workbook does not contain a VBA project.");
                    }

                    // Determine output path – keep the same file name in the Output folder.
                    string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));

                    // Save the workbook. Preserve the original format.
                    workbook.Save(outputPath);
                    Console.WriteLine($"  Saved modified workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
