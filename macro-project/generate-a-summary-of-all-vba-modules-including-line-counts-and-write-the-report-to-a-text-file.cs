// Title: Create a VBA module summary with line counts and export to a text file using Aspose.Cells for .NET
// Common Searches: how to generate a report of VBA modules and line numbers with Aspose.Cells in C# | C# Aspose.Cells example to list VBA modules and count code lines | export VBA module details to a txt file using Aspose.Cells .NET library | retrieve VBA project modules and line counts from an .xlsm workbook in C# | count lines of VBA code in each module of an Excel macro file with Aspose.Cells
// Tags: Aspose.Cells VBA module enumeration | C# count lines in VBA modules | write VBA module summary to text file | VbaProject module details extraction | generate VBA modules report .xlsm

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaModuleSummary
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses its VbaProject, and iterates through each VbaModule. For every module it obtains the name, type, and source code, counts the number of lines using a StringReader, and writes a formatted summary—including module name, type, line count, and total module count—to a specified text file. It also handles workbooks without a VBA project or without modules and logs any processing errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsm";
            string outputPath = args.Length > 1 ? args[1] : "VbaModulesReport.txt";

            try
            {
                // Load the workbook (throws if file not found or not a valid Excel file)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project; it may be null for workbooks without macros
                VbaProject vbaProject = workbook.VbaProject;

                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    if (vbaProject == null)
                    {
                        writer.WriteLine($"No VBA project found in workbook \"{Path.GetFileName(inputPath)}\".");
                        Console.WriteLine("No VBA project found.");
                        return;
                    }

                    VbaModuleCollection modules = vbaProject.Modules;

                    if (modules == null || modules.Count == 0)
                    {
                        writer.WriteLine($"VBA project exists but contains no modules in workbook \"{Path.GetFileName(inputPath)}\".");
                        Console.WriteLine("VBA project contains no modules.");
                        return;
                    }

                    writer.WriteLine($"VBA Modules Summary for \"{Path.GetFileName(inputPath)}\"");
                    writer.WriteLine(new string('=', 50));
                    writer.WriteLine();

                    foreach (VbaModule module in modules)
                    {
                        string moduleName = module.Name ?? "(Unnamed)";
                        string moduleType = module.Type.ToString();
                        string code = module.Codes ?? string.Empty;

                        // Count lines: treat both CRLF and LF as line separators
                        int lineCount = 0;
                        using (StringReader sr = new StringReader(code))
                        {
                            while (sr.ReadLine() != null)
                            {
                                lineCount++;
                            }
                        }

                        writer.WriteLine($"Module Name : {moduleName}");
                        writer.WriteLine($"Module Type : {moduleType}");
                        writer.WriteLine($"Line Count  : {lineCount}");
                        writer.WriteLine(new string('-', 30));
                    }

                    writer.WriteLine();
                    writer.WriteLine($"Total Modules: {modules.Count}");
                }

                Console.WriteLine($"VBA summary written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Ensure any failure is reported; do not hide exceptions
                Console.Error.WriteLine($"Error processing workbook \"{inputPath}\": {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
