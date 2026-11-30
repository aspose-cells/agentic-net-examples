// Title: Copy a VBA UserForm (InputForm) from one .xlsm workbook to another using Aspose.Cells for .NET
// Common Searches: C# code to copy a VBA UserForm between macro‑enabled Excel files with Aspose.Cells | how to transfer a designer module (.frx) from one .xlsm workbook to another using Aspose.Cells | Aspose.Cells AddUserForm example for moving UserForm controls and code | copy InputForm UserForm from source.xlsm to Destination.xlsm in C# | preserve VBA UserForm layout when migrating between Excel workbooks using Aspose.Cells
// Tags: Aspose.Cells adduserform method | copy VBA designer module C# | transfer userform between .xlsm workbooks | extract userform code Aspose.Cells | preserve userform layout Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace TransferUserForm
{
    // The example loads a source macro‑enabled workbook, finds the designer module named "InputForm", extracts its VBA code and binary .frx storage, then adds the same UserForm to a destination workbook using the AddUserForm API and saves the result as a new .xlsm file, preserving controls and layout.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and destination workbooks.
            const string sourcePath = "Source.xlsm";
            const string destinationPath = "Destination.xlsm";

            // Verify source file exists.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source workbook not found: {sourcePath}");
                return;
            }

            // Load the source workbook (must be macro‑enabled to contain VBA).
            Workbook sourceWorkbook;
            try
            {
                sourceWorkbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load source workbook: {ex.Message}");
                return;
            }

            // Access the VBA project and its modules in the source workbook.
            VbaProject sourceVbaProject = sourceWorkbook.VbaProject;
            VbaModuleCollection sourceModules = sourceVbaProject.Modules;

            // Locate the UserForm named "InputForm". In Aspose.Cells a UserForm is a Designer module.
            VbaModule inputFormModule = null;
            foreach (VbaModule module in sourceModules)
            {
                if (string.Equals(module.Name, "InputForm", StringComparison.OrdinalIgnoreCase) &&
                    module.Type == VbaModuleType.Designer)
                {
                    inputFormModule = module;
                    break;
                }
            }

            if (inputFormModule == null)
            {
                Console.WriteLine("UserForm \"InputForm\" not found in the source workbook.");
                return;
            }

            // Retrieve the VBA code of the UserForm.
            string formCode = inputFormModule.Codes ?? string.Empty;

            // Retrieve the designer storage (binary .frx data) for the UserForm.
            byte[] designerStorage = null;
            try
            {
                designerStorage = sourceModules.GetDesignerStorage("InputForm");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to get designer storage: {ex.Message}");
                // Continue with null storage; the form may still be added without layout.
            }

            Console.WriteLine("Successfully extracted InputForm from source workbook.");
            Console.WriteLine($"Form code length: {formCode.Length} characters");
            Console.WriteLine($"Designer storage size: {(designerStorage == null ? 0 : designerStorage.Length)} bytes");

            // Load or create the destination workbook.
            Workbook destinationWorkbook;
            if (File.Exists(destinationPath))
            {
                try
                {
                    destinationWorkbook = new Workbook(destinationPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load destination workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook if the destination does not exist.
                destinationWorkbook = new Workbook();
            }

            // Ensure the destination workbook has a VBA project.
            VbaProject destVbaProject = destinationWorkbook.VbaProject;
            VbaModuleCollection destModules = destVbaProject.Modules;

            // Add the UserForm to the destination workbook.
            try
            {
                int addedIndex = destModules.AddUserForm("InputForm", formCode, designerStorage);
                Console.WriteLine($"UserForm added to destination workbook at index {addedIndex}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add UserForm to destination workbook: {ex.Message}");
                return;
            }

            // Save the destination workbook as a macro‑enabled file.
            string outputDirectory = Path.GetDirectoryName(destinationPath) ?? string.Empty;
            string outputPath = Path.Combine(outputDirectory, "Destination_With_InputForm.xlsm");
            try
            {
                destinationWorkbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Destination workbook saved successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save destination workbook: {ex.Message}");
            }
        }
    }
}
