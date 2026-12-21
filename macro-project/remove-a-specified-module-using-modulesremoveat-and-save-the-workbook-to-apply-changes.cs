// Title: Remove a VBA module by index from an Excel workbook and save as a macro‑enabled file using Aspose.Cells for .NET (C#)
// Common Searches: C# code to delete a specific VBA module from an .xlsm file with Aspose.Cells | How to use Aspose.Cells VbaModuleCollection.RemoveAt to remove a macro module | Saving workbook after removing a VBA module using Aspose.Cells .NET | Remove VBA module at given index and preserve remaining macros in Excel with Aspose.Cells | Aspose.Cells example for deleting a VBA module and saving as Xlsb
// Tags: Aspose.Cells VbaModuleCollection.RemoveAt | delete VBA module C# Aspose.Cells | save macro-enabled workbook Aspose.Cells | remove VBA module from .xlsm Aspose.Cells | modify VBA project Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace RemoveVbaModuleDemo
{
    // The example loads an Excel workbook, checks for a VBA project, validates a supplied module index, removes the targeted VBA module using VbaModuleCollection.RemoveAt, and then saves the workbook in a macro‑enabled format (Xlsm or Xlsb) to persist the changes.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: RemoveVbaModuleDemo <inputFile> <outputFile> [moduleIndex]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                int moduleIndex = 0;

                if (args.Length >= 3 && !int.TryParse(args[2], out moduleIndex))
                {
                    Console.WriteLine("Invalid module index supplied. It must be an integer.");
                    return;
                }

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file does not exist: {inputPath}");
                    return;
                }

                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Access the collection of modules
                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("No VBA modules found in the project.");
                    return;
                }

                if (moduleIndex < 0 || moduleIndex >= modules.Count)
                {
                    Console.WriteLine($"Module index out of range. Valid range: 0 – {modules.Count - 1}");
                    return;
                }

                // Display information about the module that will be removed
                VbaModule moduleToRemove = modules[moduleIndex];
                Console.WriteLine($"Removing module at index {moduleIndex}: Name = \"{moduleToRemove.Name}\", Type = {moduleToRemove.Type}");

                // Remove the module using RemoveAt
                modules.RemoveAt(moduleIndex);
                Console.WriteLine("Module removed successfully.");

                // Save the workbook. Use a macro‑enabled format to preserve any remaining VBA.
                SaveFormat saveFormat = Path.GetExtension(outputPath).Equals(".xlsb", StringComparison.OrdinalIgnoreCase)
                    ? SaveFormat.Xlsb
                    : SaveFormat.Xlsm;

                workbook.Save(outputPath, saveFormat);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
