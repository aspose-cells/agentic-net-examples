// Title: How to load an XLSM workbook and extract its VbaProject information using Aspose.Cells in C#
// Common Searches: C# code to read VBA project from an XLSM file with Aspose.Cells | Aspose.Cells example for accessing VbaProject modules in a macro‑enabled workbook | Retrieve VBA module names and code preview from Excel macro file using .NET | Count Sub and Function procedures in Excel VBA project with Aspose.Cells | Check if an XLSM workbook contains a signed VBA project using C# | List VBA project properties such as IsProtected and IsLockedForView via Aspose.Cells
// Tags: load xlsm workbook Aspose.Cells C# | access VbaProject Aspose.Cells | enumerate VBA modules .NET | inspect VBA project properties C# | count VBA procedures Aspose.Cells | preview VBA code snippets C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaProjectDemo
{
    // The sample verifies the XLSM file exists, loads it with Aspose.Cells, obtains the associated VbaProject, and prints key metadata (project name, signing status, protection flags, module count). It then iterates through each VBA module, showing its type, name, and a 200‑character preview of the code, and finally counts the occurrences of "Sub " and "Function " to report the total number of VBA procedures found.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the macro‑enabled workbook (XLSM). Adjust as needed or pass via command line.
            string workbookPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Obtain the VBA project associated with the workbook.
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Output basic information about the VBA project.
                Console.WriteLine("=== VBA Project Information ===");
                Console.WriteLine($"Project Name          : {vbaProject.Name}");
                Console.WriteLine($"Is Signed             : {vbaProject.IsSigned}");
                Console.WriteLine($"Is Valid Signed       : {vbaProject.IsValidSigned}");
                Console.WriteLine($"Is Protected          : {vbaProject.IsProtected}");
                Console.WriteLine($"Is Locked For View    : {vbaProject.IsLockedForView}");
                Console.WriteLine($"Modules Count         : {vbaProject.Modules.Count}");

                // List each module's name and a snippet of its code (first 200 characters).
                for (int i = 0; i < vbaProject.Modules.Count; i++)
                {
                    VbaModule module = vbaProject.Modules[i];
                    Console.WriteLine($"\n--- Module {i + 1} ---");
                    Console.WriteLine($"Type   : {module.Type}");
                    Console.WriteLine($"Name   : {module.Name}");
                    string code = module.Codes ?? string.Empty;
                    string preview = code.Length > 200 ? code.Substring(0, 200) + "..." : code;
                    Console.WriteLine($"Code Preview ({preview.Length} chars):");
                    Console.WriteLine(preview);
                }

                // Example of further analysis: count procedures (Sub/Function) in all modules.
                int procedureCount = 0;
                foreach (VbaModule module in vbaProject.Modules)
                {
                    // Very simple heuristic: count occurrences of "Sub " and "Function ".
                    string code = module.Codes ?? string.Empty;
                    procedureCount += CountOccurrences(code, "Sub ");
                    procedureCount += CountOccurrences(code, "Function ");
                }
                Console.WriteLine($"\nTotal VBA procedures (Sub/Function) found: {procedureCount}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An exception occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static int CountOccurrences(string source, string substring)
        {
            if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(substring))
                return 0;

            int count = 0;
            int index = 0;
            while ((index = source.IndexOf(substring, index, StringComparison.OrdinalIgnoreCase)) != -1)
            {
                count++;
                index += substring.Length;
            }
            return count;
        }
    }
}
