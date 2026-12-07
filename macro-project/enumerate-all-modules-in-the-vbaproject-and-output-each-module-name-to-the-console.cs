// Title: List all VBA modules in a macro‑enabled XLSM workbook and output their names using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to list VBA modules from an .xlsm file | retrieve VbaProject module collection with Aspose.Cells .NET | enumerate VBA modules and display their types using Aspose.Cells in C# | list macro modules in Excel workbook via Aspose.Cells API | console application to show VBA module names from a macro‑enabled workbook in .NET | Aspose.Cells VbaModuleCollection iteration example in C# | get VBA module names from Excel file using Aspose.Cells library
// Tags: Aspose.Cells enumerate VBA modules | C# list VBA modules from XLSM | VbaProject module collection retrieval | display VBA module names Aspose.Cells | output VBA module type .NET | macro-enabled workbook VBA module enumeration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaModuleEnumerator
{
    // A C# console program that validates a path to an .xlsm file, loads it with Aspose.Cells, accesses the workbook's VbaProject, checks for available modules, and iterates through the VbaModuleCollection to print each module's name (or a placeholder) and its type, while handling missing files and runtime errors.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsVbaModuleEnumerator <path-to-xlsm-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Verify that the file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically detects the format.
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project. It can be null for non‑macro workbooks.
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Get the collection of modules.
                VbaModuleCollection modules = vbaProject.Modules;

                // If there are no modules, inform the user.
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("The VBA project exists but contains no modules.");
                    return;
                }

                // Enumerate and output each module name.
                Console.WriteLine($"VBA Project \"{vbaProject.Name}\" contains {modules.Count} module(s):");
                for (int i = 0; i < modules.Count; i++)
                {
                    VbaModule module = modules[i];
                    // Module.Name can be null/empty for some built‑in modules; handle gracefully.
                    string moduleName = string.IsNullOrEmpty(module.Name) ? "<Unnamed>" : module.Name;
                    Console.WriteLine($"  [{i}] {moduleName} (Type: {module.Type})");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                // For debugging purposes you might want to see the stack trace.
                // Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
