// Title: Find duplicate VBA module names in an .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to list duplicate VBA module names in an Excel .xlsm file with Aspose.Cells | how to check for repeated VBA module names in a macro-enabled workbook using Aspose.Cells .NET | detect VBA module name collisions across modules in an Excel workbook programmatically | Aspose.Cells VbaProject find modules with same name in C# | identify duplicate module names in Excel macro project using Aspose.Cells library
// Tags: Aspose.Cells VbaProject module listing | identify module name duplicates in .xlsm | C# duplicate VBA module lookup | macro-enabled workbook module audit | enumerate repeated VBA modules Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace DuplicateVbaMacroDetector
{
    // The example loads a macro‑enabled workbook with Aspose.Cells, accesses its VbaProject, iterates through all VbaModule objects, records each module name (case‑insensitive) and the indices where they appear, and then reports any names that occur in more than one module, indicating duplicate VBA module names.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: DuplicateVbaMacroDetector <path-to-workbook.xlsm>");
                return;
            }

            string workbookPath = args[0];

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (Aspose.Cells can load any Excel format; macro-enabled files keep VBA project)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("No VBA modules found in the workbook.");
                    return;
                }

                // Dictionary to track module names and the indices where they appear
                Dictionary<string, List<int>> nameMap = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);

                for (int i = 0; i < modules.Count; i++)
                {
                    VbaModule module = modules[i];
                    string moduleName = module.Name ?? string.Empty;

                    if (!nameMap.ContainsKey(moduleName))
                    {
                        nameMap[moduleName] = new List<int>();
                    }
                    nameMap[moduleName].Add(i);
                }

                // Find and report duplicates
                bool duplicatesFound = false;
                foreach (var kvp in nameMap)
                {
                    if (kvp.Value.Count > 1)
                    {
                        duplicatesFound = true;
                        Console.WriteLine($"Duplicate module name: \"{kvp.Key}\" found in indices: {string.Join(", ", kvp.Value)}");
                    }
                }

                if (!duplicatesFound)
                {
                    Console.WriteLine("No duplicate VBA module names were detected.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
