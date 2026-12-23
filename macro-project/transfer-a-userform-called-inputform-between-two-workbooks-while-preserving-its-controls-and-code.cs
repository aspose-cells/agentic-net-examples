using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace TransferUserForm
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string sourcePath = "SourceWorkbook.xlsm";
            const string targetPath = "TargetWorkbook.xlsm";
            const string outputPath = "TargetWorkbook_WithInputForm.xlsm";

            // Verify source file exists
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source workbook not found: {sourcePath}");
                return;
            }

            // Load the source workbook (must be macro‑enabled)
            Workbook sourceWb;
            try
            {
                sourceWb = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load source workbook: {ex.Message}");
                return;
            }

            // Access VBA project in source
            VbaProject sourceVba = sourceWb.VbaProject;
            VbaModuleCollection sourceModules = sourceVba.Modules;

            // Locate the UserForm named "InputForm"
            VbaModule inputFormModule = null;
            foreach (VbaModule mod in sourceModules)
            {
                if (mod.Type == VbaModuleType.Designer &&
                    string.Equals(mod.Name, "InputForm", StringComparison.OrdinalIgnoreCase))
                {
                    inputFormModule = mod;
                    break;
                }
            }

            if (inputFormModule == null)
            {
                Console.WriteLine("UserForm 'InputForm' was not found in the source workbook.");
                return;
            }

            // Retrieve the VBA code of the form
            string formCode = inputFormModule.Codes;
            if (string.IsNullOrEmpty(formCode))
            {
                Console.WriteLine("The UserForm has no VBA code. Transfer aborted.");
                return;
            }

            // Retrieve the designer storage (binary .frx data)
            byte[] designerStorage = sourceModules.GetDesignerStorage(inputFormModule.Name);
            if (designerStorage == null || designerStorage.Length == 0)
            {
                Console.WriteLine("Designer storage for 'InputForm' is missing or empty. Transfer aborted.");
                return;
            }

            // Load or create the target workbook
            Workbook targetWb;
            if (File.Exists(targetPath))
            {
                try
                {
                    targetWb = new Workbook(targetPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load target workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook if the target does not exist
                targetWb = new Workbook();
            }

            // Ensure the target workbook has a VBA project (required for macro‑enabled files)
            VbaProject targetVba = targetWb.VbaProject;
            VbaModuleCollection targetModules = targetVba.Modules;

            // If a module with the same name already exists, remove it to avoid duplication errors
            try
            {
                targetModules.Remove("InputForm");
                Console.WriteLine("Existing 'InputForm' removed from target workbook.");
            }
            catch
            {
                // Ignored – module may not exist
            }

            // Add the UserForm to the target workbook
            try
            {
                int addedIndex = targetModules.AddUserForm(inputFormModule.Name, formCode, designerStorage);
                Console.WriteLine($"UserForm 'InputForm' added to target workbook at index {addedIndex}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error adding UserForm to target workbook: {ex.Message}");
                return;
            }

            // Save the target workbook as a macro‑enabled file
            try
            {
                targetWb.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Target workbook saved successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save target workbook: {ex.Message}");
            }
        }
    }
}