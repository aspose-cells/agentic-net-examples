using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace PreserveMacrosAndUserForms
{
    class Program
    {
        /// <summary>
        /// Copies all VBA modules, including UserForms with their designer storage,
        /// from a source macro‑enabled workbook to a new workbook while preserving
        /// the original functionality.
        /// </summary>
        /// <param name="args">
        /// args[0] – path to the source .xlsm file (required)
        /// args[1] – path to the destination .xlsm file (optional, defaults to "CopyOfSource.xlsm")
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PreserveMacrosAndUserForms <source.xlsm> [destination.xlsm]");
                return;
            }

            string sourcePath = args[0];
            string destPath = args.Length > 1 ? args[1] : "CopyOfSource.xlsm";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook (must be macro‑enabled)
                Workbook sourceWb = new Workbook(sourcePath);
                VbaProject sourceVba = sourceWb.VbaProject;
                VbaModuleCollection sourceModules = sourceVba.Modules;

                // Create a new workbook that will receive the copied VBA project
                Workbook destWb = new Workbook();
                VbaProject destVba = destWb.VbaProject;
                VbaModuleCollection destModules = destVba.Modules;

                Console.WriteLine($"Copying {sourceModules.Count} VBA module(s) from \"{Path.GetFileName(sourcePath)}\"...");

                // Iterate through each module in the source workbook
                for (int i = 0; i < sourceModules.Count; i++)
                {
                    VbaModule srcModule = sourceModules[i];
                    string moduleName = srcModule.Name;
                    string moduleCode = srcModule.Codes;
                    VbaModuleType moduleType = srcModule.Type;

                    // Attempt to retrieve designer storage – non‑null indicates a UserForm
                    byte[] designerStorage = sourceModules.GetDesignerStorage(moduleName);

                    if (designerStorage != null && designerStorage.Length > 0)
                    {
                        // This is a UserForm; use AddUserForm to preserve designer data
                        int addedIndex = destModules.AddUserForm(moduleName, moduleCode, designerStorage);
                        Console.WriteLine($"  UserForm \"{moduleName}\" copied (index {addedIndex}).");
                    }
                    else
                    {
                        // Regular VBA module (Standard, Class, etc.)
                        int addedIndex = destModules.Add(moduleType, moduleName);
                        destModules[addedIndex].Codes = moduleCode;
                        Console.WriteLine($"  {moduleType} module \"{moduleName}\" copied (index {addedIndex}).");
                    }
                }

                // Save the destination workbook as a macro‑enabled file
                destWb.Save(destPath, SaveFormat.Xlsm);
                Console.WriteLine($"Successfully saved copied workbook to \"{destPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}