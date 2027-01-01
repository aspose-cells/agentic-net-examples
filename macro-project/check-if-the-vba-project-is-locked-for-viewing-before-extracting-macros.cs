// Title: Check if an Excel VBA project is locked before extracting macros using Aspose.Cells for C#
// Common Searches: C# code to detect locked VBA project in an Excel file with Aspose.Cells | how to skip macro extraction when VBA project is password protected using Aspose.Cells | Aspose.Cells VbaProject IsLockedForView property example in .NET | extract VBA modules from .xlsm only if the project is not locked for viewing with C# | determine if an Excel workbook contains a locked VBA project before reading macros
// Tags: export VBA modules to files Aspose.Cells | VbaModuleType file extension mapping Aspose.Cells | skip non‑textual VBA modules Aspose.Cells | conditional macro extraction based on lock status | Aspose.Cells VBA project IsLockedForView check

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaMacroExtractor
{
    // The sample loads an Excel workbook with Aspose.Cells, verifies that a VBA project exists and is not locked for viewing via the IsLockedForView flag, then iterates through each VBA module, maps its type to an appropriate file extension, and writes the textual code to separate files while skipping modules without code.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: VbaMacroExtractor <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the workbook file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (supports .xlsm, .xls, etc.)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is locked for viewing
                if (vbaProject.IsLockedForView)
                {
                    Console.WriteLine("The VBA project is locked for viewing. Macros cannot be extracted.");
                    return;
                }

                // Ensure there is at least one module
                if (vbaProject.Modules == null || vbaProject.Modules.Count == 0)
                {
                    Console.WriteLine("The VBA project does not contain any modules.");
                    return;
                }

                // Create an output directory next to the source file
                string outputDir = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_VbaModules");

                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Extracting VBA modules to: {outputDir}");

                // Iterate through each module and write its code to a file
                for (int i = 0; i < vbaProject.Modules.Count; i++)
                {
                    VbaModule module = vbaProject.Modules[i];
                    string moduleName = string.IsNullOrWhiteSpace(module.Name) ? $"Module{i + 1}" : module.Name;
                    string extension = GetExtensionForModuleType(module.Type);
                    string fileName = $"{moduleName}{extension}";
                    string filePath = Path.Combine(outputDir, fileName);

                    // Skip modules without textual code (e.g., Designer binary data)
                    if (string.IsNullOrEmpty(module.Codes))
                    {
                        Console.WriteLine($"Skipping module '{moduleName}' (no textual code).");
                        continue;
                    }

                    try
                    {
                        File.WriteAllText(filePath, module.Codes);
                        Console.WriteLine($"Saved module '{moduleName}' as {fileName}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write module '{moduleName}': {ex.Message}");
                    }
                }

                Console.WriteLine("Macro extraction completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string GetExtensionForModuleType(VbaModuleType type)
        {
            // Map known module types to conventional extensions.
            // The enum may not contain Standard or UserForm in some versions,
            // so we handle the most common types and fall back to .txt.
            switch (type)
            {
                case VbaModuleType.Class:
                    return ".cls";
                case VbaModuleType.Designer:
                    // Designer modules usually accompany a .frm file; .frx holds binary data.
                    return ".frx";
                case VbaModuleType.Procedural:
                    // Procedural modules contain standard VBA code.
                    return ".bas";
                default:
                    // For any other/unknown types, use a generic text extension.
                    return ".txt";
            }
        }
    }
}
