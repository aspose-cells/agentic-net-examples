// Title: Copy a VBA module from one .xlsm workbook to another while preserving code and designer storage using Aspose.Cells for .NET (C#)
// Common Searches: how to copy a VBA module from a macro‑enabled workbook to another workbook using Aspose.Cells C# | Aspose.Cells C# example for transferring VBA code and userform designer data between .xlsm files | preserve VBA designer storage when duplicating a module with Aspose.Cells in .NET | C# program to duplicate a VBA module from source.xlsm to destination.xlsm using Aspose.Cells | transfer VBA module code and designer storage between .xlsm workbooks in C#
// Tags: duplicate VBA module Aspose.Cells C# | transfer VBA code between .xlsm workbooks | preserve VBA userform designer storage | add VbaProject module programmatically | save workbook as Xlsm with VBA

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaModuleCopyDemo
{
    // The example loads a macro‑enabled source workbook, selects a VBA module (by name or the first one), creates or loads a destination workbook, adds a new module with the same type and name, copies the module's source code, copies designer storage for UserForm modules, and saves the result as an Xlsm file, ensuring the VBA functionality is retained.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to source workbook (must be macro‑enabled, e.g., .xlsm)
        /// args[1] - path to destination workbook (existing file or a new file name)
        /// args[2] - (optional) name of the VBA module to copy; if omitted the first module is used
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: VbaModuleCopyDemo <source.xlsm> <dest.xlsm> [moduleName]");
                return;
            }

            string sourcePath = args[0];
            string destPath = args[1];
            string moduleNameToCopy = args.Length >= 3 ? args[2] : null;

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            try
            {
                // Load source workbook (must be macro‑enabled to contain a VBA project)
                Workbook sourceWb = new Workbook(sourcePath);
                VbaProject sourceVba = sourceWb.VbaProject;

                if (sourceVba == null || sourceVba.Modules.Count == 0)
                {
                    Console.WriteLine("Source workbook does not contain any VBA modules.");
                    return;
                }

                // Determine which module to copy
                VbaModule sourceModule = null;
                if (!string.IsNullOrEmpty(moduleNameToCopy))
                {
                    // Try to get by name
                    try
                    {
                        sourceModule = sourceVba.Modules[moduleNameToCopy];
                    }
                    catch (ArgumentException)
                    {
                        Console.WriteLine($"Module named '{moduleNameToCopy}' not found in source workbook.");
                        return;
                    }
                }
                else
                {
                    // Use the first module
                    sourceModule = sourceVba.Modules[0];
                }

                Console.WriteLine($"Copying module '{sourceModule.Name}' (Type: {sourceModule.Type})");

                // Load or create destination workbook
                Workbook destWb;
                if (File.Exists(destPath))
                {
                    destWb = new Workbook(destPath);
                }
                else
                {
                    // Create a new workbook; it will be saved as macro‑enabled later
                    destWb = new Workbook();
                }

                VbaProject destVba = destWb.VbaProject;
                if (destVba == null)
                {
                    // This should not happen because Workbook always exposes a VbaProject instance,
                    // but we keep the check for completeness.
                    Console.WriteLine("Failed to obtain VBA project from destination workbook.");
                    return;
                }

                // Add a new module to the destination with the same type and name
                int destIndex = destVba.Modules.Add(sourceModule.Type, sourceModule.Name);
                VbaModule destModule = destVba.Modules[destIndex];

                // Copy the VBA source code
                destModule.Codes = sourceModule.Codes;

                // If the module is a Designer (UserForm) also copy its binary designer storage
                if (sourceModule.Type == VbaModuleType.Designer)
                {
                    byte[] designerData = sourceVba.Modules.GetDesignerStorage(sourceModule.Name);
                    if (designerData != null && designerData.Length > 0)
                    {
                        destVba.Modules.AddDesignerStorage(sourceModule.Name, designerData);
                        Console.WriteLine("Designer storage copied.");
                    }
                    else
                    {
                        Console.WriteLine("No designer storage found for the Designer module.");
                    }
                }

                // Save the destination workbook as a macro‑enabled file
                // Ensure the format is Xlsm (or Xlsb) to retain VBA
                string savePath = Path.GetFullPath(destPath);
                destWb.Save(savePath, SaveFormat.Xlsm);
                Console.WriteLine($"Module copied successfully. Destination saved to: {savePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
