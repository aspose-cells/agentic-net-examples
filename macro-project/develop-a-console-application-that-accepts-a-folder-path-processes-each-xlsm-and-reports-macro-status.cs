// Title: C# console application to enumerate .xlsm files in a folder and report VBA macro presence, modules, and protection using Aspose.Cells
// Common Searches: how to list VBA modules for each .xlsm workbook using Aspose.Cells in C# | C# console program to check if Excel macro‑enabled files contain a VBA project with Aspose.Cells | batch process .xlsm files to get macro protection and signature status using Aspose.Cells .NET | using Aspose.Cells to detect signed VBA projects across multiple Excel files in C# | report macro count and module names for a folder of .xlsm files with Aspose.Cells API
// Tags: batch read xlsm files Aspose.Cells | macro presence detection Aspose.Cells | extract vba module information Aspose.Cells | evaluate vba project protection Aspose.Cells | identify signed vba projects Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace MacroStatusReporter
{
    // The console app receives a folder path, scans the directory for .xlsm workbooks, loads each with Aspose.Cells, determines whether a VBA project exists, lists module names and types, and reports protection and signature status, outputting results to the console while handling errors.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: MacroStatusReporter <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Get all .xlsm files in the folder (non‑recursive)
            string[] xlsmFiles = Directory.GetFiles(folderPath, "*.xlsm", SearchOption.TopDirectoryOnly);

            if (xlsmFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsm files found in \"{folderPath}\".");
                return;
            }

            Console.WriteLine($"Processing {xlsmFiles.Length} .xlsm file(s) in \"{folderPath}\"...\n");

            foreach (string filePath in xlsmFiles)
            {
                try
                {
                    // Load the workbook. Aspose.Cells automatically loads the VBA project if present.
                    Workbook workbook = new Workbook(filePath);

                    Console.WriteLine($"File: {Path.GetFileName(filePath)}");

                    // Check for VBA project
                    VbaProject vbaProject = workbook.VbaProject;

                    if (vbaProject == null)
                    {
                        Console.WriteLine("  Macro Status: No VBA project (no macros).");
                    }
                    else
                    {
                        Console.WriteLine("  Macro Status: VBA project detected (macros present).");

                        // Number of modules
                        int moduleCount = vbaProject.Modules.Count;
                        Console.WriteLine($"  Modules Count: {moduleCount}");

                        // List module names and types (optional, but useful)
                        for (int i = 0; i < moduleCount; i++)
                        {
                            VbaModule module = vbaProject.Modules[i];
                            Console.WriteLine($"    [{i}] Name: \"{module.Name}\", Type: {module.Type}");
                        }

                        // Protection information
                        Console.WriteLine($"  Is Protected: {vbaProject.IsProtected}");
                        Console.WriteLine($"  Is Locked For View: {vbaProject.IsLockedForView}");

                        // Signature information
                        Console.WriteLine($"  Is Signed: {vbaProject.IsSigned}");
                        Console.WriteLine($"  Is Valid Signed: {vbaProject.IsValidSigned}");
                    }

                    Console.WriteLine(); // Blank line between files
                }
                catch (Exception ex)
                {
                    // Report any exception that occurs while processing the file
                    Console.WriteLine($"Error processing file \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    Console.WriteLine($"Stack Trace: {ex.StackTrace}\n");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
