// Title: Generate a detailed VBA module report with line counts and export it as a UTF-8 text file using Aspose.Cells for .NET (C#)
// Common Searches: how to list VBA modules and line numbers using Aspose.Cells in C# | Aspose.Cells C# create text file containing VBA module summary | count lines of code in each VBA module of an Excel workbook with Aspose.Cells | export VBA project details to a UTF-8 report file using .NET | C# program to read VBA project and generate module report from workbook
// Tags: Aspose.Cells retrieve VBA modules | C# write VBA module details to UTF-8 file | calculate line count for VBA code with Aspose.Cells | extract VBA project information from Excel workbook | generate summary of VBA modules using .NET

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaModuleSummary
{
    // The example loads an Excel workbook with Aspose.Cells, checks for an embedded VBA project, iterates through each VbaModule to obtain its name, type, and source code, counts the lines handling both CRLF and LF line endings, builds a formatted report, and writes the summary to a UTF‑8 text file. It also includes argument validation, default output path handling, and error reporting.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: VbaModuleSummary <inputWorkbookPath> [outputReportPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    string folder = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                    outputPath = Path.Combine(folder, "VbaModulesReport.txt");
                }

                // Load the workbook (Aspose.Cells automatically detects format)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    File.WriteAllText(outputPath, "No VBA project found in the workbook.");
                    return;
                }

                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("The VBA project contains no modules.");
                    File.WriteAllText(outputPath, "VBA project is empty – no modules found.");
                    return;
                }

                // Build the report
                StringBuilder reportBuilder = new StringBuilder();
                reportBuilder.AppendLine($"VBA Modules Summary for \"{Path.GetFileName(inputPath)}\"");
                reportBuilder.AppendLine(new string('=', 50));
                reportBuilder.AppendLine();

                foreach (VbaModule module in modules)
                {
                    // Module name
                    string name = module.Name ?? "(Unnamed)";
                    // Module type (enum)
                    VbaModuleType type = module.Type;
                    // VBA source code (may be null)
                    string code = module.Codes ?? string.Empty;

                    // Count lines – treat both CRLF and LF as line separators
                    int lineCount = 0;
                    if (!string.IsNullOrEmpty(code))
                    {
                        // Split on \r\n first, then on remaining \n to handle mixed line endings
                        string[] lines = code.Replace("\r\n", "\n").Split('\n');
                        lineCount = lines.Length;
                    }

                    reportBuilder.AppendLine($"Module Name : {name}");
                    reportBuilder.AppendLine($"Module Type : {type}");
                    reportBuilder.AppendLine($"Line Count  : {lineCount}");
                    reportBuilder.AppendLine(new string('-', 30));
                }

                // Write the report to the output file
                File.WriteAllText(outputPath, reportBuilder.ToString(), Encoding.UTF8);
                Console.WriteLine($"Report successfully written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Unexpected errors are reported to the console and also written to the output file if possible
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
