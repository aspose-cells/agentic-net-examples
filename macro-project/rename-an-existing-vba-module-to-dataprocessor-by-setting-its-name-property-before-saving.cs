// Title: Rename a VBA module to "DataProcessor" using Aspose.Cells for .NET and save the macro‑enabled workbook
// Common Searches: C# code to change the name of a VBA module in an Xlsm file with Aspose.Cells | How to set VbaModule.Name property in Aspose.Cells .NET before saving workbook | Renaming the first VBA module programmatically using Aspose.Cells for .NET | Update VBA module identifier in a macro‑enabled Excel workbook via C# Aspose.Cells | Aspose.Cells example for renaming VBA modules in .NET projects
// Tags: set vba module name aspose.cells | rename vba module xlsm aspose.cells | modify vba project macro-enabled workbook c# | asp.net vba module renaming example | aspose.cells change vba module identifier

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaRename
{
    // The sample loads a macro‑enabled Excel workbook, checks for a VBA project and at least one module, renames the first VbaModule to "DataProcessor" by assigning its Name property, and then saves the workbook as an Xlsm file to retain the VBA changes.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsm";
            string outputPath = "output.xlsm";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook (must be a macro‑enabled format to retain VBA)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.Error.WriteLine("Error: The workbook does not contain a VBA project.");
                    return;
                }

                // Ensure there is at least one module to rename
                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.Error.WriteLine("Error: No VBA modules found in the project.");
                    return;
                }

                // For demonstration, rename the first module.
                // If you need to target a specific module, locate it by its current name or type.
                VbaModule targetModule = modules[0];
                Console.WriteLine($"Original module name: \"{targetModule.Name}\" (Type: {targetModule.Type})");

                // Set the new name
                targetModule.Name = "DataProcessor";
                Console.WriteLine($"Module renamed to: \"{targetModule.Name}\"");

                // Save the workbook as a macro‑enabled file to preserve VBA changes
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures
                Console.Error.WriteLine("An exception occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
