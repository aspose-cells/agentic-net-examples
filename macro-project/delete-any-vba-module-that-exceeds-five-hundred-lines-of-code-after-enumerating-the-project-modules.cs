// Title: Remove VBA modules longer than 500 lines from an .xlsm workbook using Aspose.Cells for .NET
// Common Searches: how to delete VBA modules with more than 500 lines using Aspose.Cells in C# | enumerate VBA modules in a macro-enabled Excel file and remove large ones with Aspose.Cells | C# code to filter and delete VBA modules by line count in an .xlsm workbook | Aspose.Cells VbaProject remove modules exceeding line limit | save cleaned macro-enabled workbook after removing large VBA modules with Aspose.Cells
// Tags: Aspose.Cells delete VBA modules by line count | filter VbaProject modules over 500 lines | macro-enabled Excel workbook cleanup C# | save cleaned .xlsm workbook Aspose.Cells | enumerate VBA modules Aspose.Cells VbaProject

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaModuleCleaner
{
    // The utility loads a macro‑enabled .xlsm workbook, accesses its VbaProject, iterates the VbaModuleCollection in reverse, counts the lines of each module's code, removes any module exceeding 500 lines, and saves the workbook back in the .xlsm format while preserving macros.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: AsposeCellsVbaModuleCleaner.exe <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (must be a macro-enabled format, e.g., .xlsm)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project. No modules to process.");
                    return;
                }

                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("No VBA modules found in the project.");
                    return;
                }

                Console.WriteLine($"Total VBA modules before cleanup: {modules.Count}");

                // Iterate backwards so removal does not affect the index of remaining items
                for (int i = modules.Count - 1; i >= 0; i--)
                {
                    VbaModule module = modules[i];
                    string code = module.Codes ?? string.Empty;

                    // Count lines – treat both CRLF and LF as line separators
                    int lineCount = 0;
                    if (code.Length > 0)
                    {
                        // Split on both '\r' and '\n' but avoid counting empty entries caused by CRLF pair
                        string[] lines = code.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
                        lineCount = lines.Length;
                    }

                    if (lineCount > 500)
                    {
                        string moduleName = module.Name;
                        modules.RemoveAt(i);
                        Console.WriteLine($"Removed module \"{moduleName}\" (lines: {lineCount}).");
                    }
                    else
                    {
                        Console.WriteLine($"Kept module \"{module.Name}\" (lines: {lineCount}).");
                    }
                }

                Console.WriteLine($"Total VBA modules after cleanup: {modules.Count}");

                // Save the workbook. Preserve macro-enabled format.
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
