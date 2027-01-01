using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CopyMacrosDemo
{
    class Program
    {
        /// <summary>
        /// Copies all VBA macros (including code modules, class modules, userforms and designer storage)
        /// from a source workbook to a destination workbook while preserving macro security settings.
        /// </summary>
        /// <param name="args">
        /// args[0] - full path to the source workbook (must be a macro‑enabled file, e.g., .xlsm)
        /// args[1] - full path to the destination workbook (can be any workbook; will be saved as .xlsm)
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: CopyMacrosDemo.exe <sourceWorkbookPath> <destinationWorkbookPath>");
                return;
            }

            string sourcePath = args[0];
            string destPath   = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load source workbook
                Workbook srcWorkbook = new Workbook(sourcePath);

                // Load destination workbook if it exists; otherwise create a new one
                Workbook destWorkbook;
                if (File.Exists(destPath))
                {
                    destWorkbook = new Workbook(destPath);
                }
                else
                {
                    destWorkbook = new Workbook(); // creates a new workbook with a default sheet
                }

                // ------------------------------------------------------------
                // 1. Prepare destination VBA project
                // ------------------------------------------------------------
                VbaProject srcVba = srcWorkbook.VbaProject;
                VbaProject destVba = destWorkbook.VbaProject;

                // Clear any existing modules in the destination to avoid name clashes
                destVba.Modules.Clear();

                // ------------------------------------------------------------
                // 2. Copy each VBA module
                // ------------------------------------------------------------
                foreach (VbaModule srcModule in srcVba.Modules)
                {
                    // Add a new module with the same type and name in the destination project
                    int newIndex = destVba.Modules.Add(srcModule.Type, srcModule.Name);
                    VbaModule destModule = destVba.Modules[newIndex];

                    // Copy the source code (for standard, class and designer modules)
                    if (!string.IsNullOrEmpty(srcModule.Codes))
                    {
                        destModule.Codes = srcModule.Codes;
                    }

                    // Copy designer storage if present
                    byte[] designerData = srcVba.Modules.GetDesignerStorage(srcModule.Name);
                    if (designerData != null && designerData.Length > 0)
                    {
                        if (srcModule.Type == VbaModuleType.Designer)
                        {
                            // Designer modules (userforms) – add storage directly
                            destVba.Modules.AddDesignerStorage(srcModule.Name, designerData);
                        }
                        else
                        {
                            // For other module types that may contain designer data, use AddUserForm
                            destVba.Modules.AddUserForm(srcModule.Name, srcModule.Codes ?? string.Empty, designerData);
                        }
                    }
                }

                // ------------------------------------------------------------
                // 3. Save the destination workbook as a macro‑enabled file
                // ------------------------------------------------------------
                string destDirectory = Path.GetDirectoryName(destPath) ?? Directory.GetCurrentDirectory();
                string destFileName   = Path.GetFileNameWithoutExtension(destPath);
                string outputPath     = Path.Combine(destDirectory, destFileName + "_WithMacros.xlsm");

                destWorkbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Macros successfully copied. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}