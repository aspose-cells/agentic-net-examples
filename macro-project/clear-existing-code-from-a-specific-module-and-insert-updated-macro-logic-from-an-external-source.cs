// Title: C# program to clear a VBA module and import new macro code from a text file into a macro‑enabled Excel workbook using Aspose.Cells
// Common Searches: Aspose.Cells C# clear existing VBA module and load new macro code from a .txt file | Replace code in a specific VBA module of an XLSM workbook with Aspose.Cells for .NET | Programmatically add a procedural VBA module to a macro‑enabled Excel file using Aspose.Cells | Update a macro‑enabled workbook by importing external VBA source in C# | Create or update a VBA project in an XLSM file with Aspose.Cells and external macro text
// Tags: replace VBA module code Aspose.Cells | clear VBA module C# | import external macro text into XLSM | add procedural VBA module Aspose.Cells | save updated macro-enabled workbook .NET | ensure VBA project exists Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example loads a macro‑enabled workbook, creates a VBA project if missing, finds or adds the specified VBA module, clears its existing code, reads new macro code from an external text file, assigns the code to the module, and saves the workbook as an updated XLSM file using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the input macro-enabled workbook (e.g., input.xlsm)
        // 1 - Name of the VBA module to be cleared and updated
        // 2 - Path to the external file containing the new macro code (e.g., newMacro.txt)
        if (args.Length != 3)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbook.xlsm> <moduleName> <macroSource.txt>");
            return;
        }

        string workbookPath = args[0];
        string moduleName = args[1];
        string macroSourcePath = args[2];

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: Workbook file not found: {workbookPath}");
            return;
        }

        if (!File.Exists(macroSourcePath))
        {
            Console.WriteLine($"Error: Macro source file not found: {macroSourcePath}");
            return;
        }

        try
        {
            // Load the workbook. It must be a macro-enabled format (XLSM, XLSB, etc.).
            Workbook workbook = new Workbook(workbookPath);

            // Ensure a VBA project exists. If not, create one by saving as XLSM and reloading.
            if (workbook.VbaProject == null)
            {
                Console.WriteLine("Workbook does not contain a VBA project. Creating a new macro-enabled workbook.");
                string tempPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "temp_macro.xlsm");
                workbook.Save(tempPath, SaveFormat.Xlsm);
                workbook = new Workbook(tempPath);
                File.Delete(tempPath);
            }

            VbaProject vbaProject = workbook.VbaProject;

            // Locate the target module by name (case‑insensitive).
            VbaModule targetModule = null;
            foreach (VbaModule mod in vbaProject.Modules)
            {
                if (string.Equals(mod.Name, moduleName, StringComparison.OrdinalIgnoreCase))
                {
                    targetModule = mod;
                    break;
                }
            }

            // If the module does not exist, add a new procedural module with the requested name.
            if (targetModule == null)
            {
                Console.WriteLine($"Module \"{moduleName}\" not found. Adding a new procedural module.");
                int newIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, moduleName);
                targetModule = vbaProject.Modules[newIndex];
            }

            // Clear any existing VBA code.
            targetModule.Codes = string.Empty;

            // Read the new macro code from the external source file.
            string newMacroCode = File.ReadAllText(macroSourcePath);
            targetModule.Codes = newMacroCode;

            // Determine output path (original name with "_updated" suffix).
            string outputDirectory = Path.GetDirectoryName(workbookPath) ?? "";
            string outputFileName = Path.GetFileNameWithoutExtension(workbookPath) + "_updated.xlsm";
            string outputPath = Path.Combine(outputDirectory, outputFileName);

            // Save the workbook with the updated VBA project.
            workbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook saved successfully: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
