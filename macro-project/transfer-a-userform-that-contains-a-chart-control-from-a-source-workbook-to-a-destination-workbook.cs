// Title: Transfer a VBA UserForm with chart control from one XLSM workbook to another using Aspose.Cells for .NET (C#)
// Common Searches: how to move a VBA UserForm from one macro‑enabled Excel file to another using Aspose.Cells C# | Aspose.Cells C# copy UserForm designer storage and code between XLSM workbooks | C# example for adding or overwriting a UserForm in a destination workbook with Aspose.Cells | transfer chart control inside a VBA UserForm using Aspose.Cells VbaModuleCollection | load source workbook and export UserForm to another XLSM using Aspose.Cells API
// Tags: Aspose.Cells VbaModuleCollection AddUserForm method | copy VBA UserForm designer storage C# | transfer UserForm between macro-enabled workbooks | overwrite existing UserForm in destination workbook | preserve chart control during UserForm migration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace TransferUserForm
{
    // The example loads a source XLSM workbook, extracts the designer‑type VBA module (code and binary designer storage) for a specified UserForm that contains a chart control, creates or opens a destination workbook, removes any existing UserForm with the same name, adds the extracted form to the destination using VbaModuleCollection.AddUserForm, and saves the result as a macro‑enabled Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Input parameters – adjust these paths as needed or pass via args.
            // -----------------------------------------------------------------
            string sourcePath = args.Length > 0 ? args[0] : "SourceWithUserForm.xlsm";
            string destinationPath = args.Length > 1 ? args[1] : "DestinationWithUserForm.xlsm";
            string userFormName = "UserForm1"; // name of the form to transfer

            // Validate source file existence
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // -------------------------------------------------------------
                // Load source workbook and locate the UserForm module.
                // -------------------------------------------------------------
                Workbook srcWorkbook = new Workbook(sourcePath);
                VbaProject srcVbaProject = srcWorkbook.VbaProject;
                VbaModuleCollection srcModules = srcVbaProject.Modules;

                VbaModule srcUserFormModule = null;
                foreach (VbaModule module in srcModules)
                {
                    if (module.Type == VbaModuleType.Designer && string.Equals(module.Name, userFormName, StringComparison.OrdinalIgnoreCase))
                    {
                        srcUserFormModule = module;
                        break;
                    }
                }

                if (srcUserFormModule == null)
                {
                    Console.WriteLine($"Error: UserForm \"{userFormName}\" not found in source workbook.");
                    return;
                }

                // Retrieve VBA code (may be empty for a pure designer form) and designer storage.
                string formCode = srcUserFormModule.Codes ?? string.Empty;
                byte[] designerStorage = srcModules.GetDesignerStorage(srcUserFormModule.Name);

                if (designerStorage == null || designerStorage.Length == 0)
                {
                    Console.WriteLine("Warning: Designer storage for the UserForm is empty. The visual layout may not be transferred correctly.");
                }

                // -------------------------------------------------------------
                // Load (or create) destination workbook.
                // -------------------------------------------------------------
                Workbook destWorkbook;
                if (File.Exists(destinationPath))
                {
                    destWorkbook = new Workbook(destinationPath);
                }
                else
                {
                    destWorkbook = new Workbook(); // creates a new workbook with a default sheet
                }

                VbaProject destVbaProject = destWorkbook.VbaProject;
                VbaModuleCollection destModules = destVbaProject.Modules;

                // Check if a UserForm with the same name already exists in destination.
                bool alreadyExists = false;
                foreach (VbaModule module in destModules)
                {
                    if (module.Type == VbaModuleType.Designer && string.Equals(module.Name, userFormName, StringComparison.OrdinalIgnoreCase))
                    {
                        alreadyExists = true;
                        break;
                    }
                }

                if (alreadyExists)
                {
                    Console.WriteLine($"Info: Destination workbook already contains a UserForm named \"{userFormName}\". It will be overwritten.");
                    // Remove existing form before adding the new one.
                    destModules.Remove(userFormName);
                }

                // -------------------------------------------------------------
                // Add the UserForm to the destination workbook.
                // -------------------------------------------------------------
                int addedIndex = destModules.AddUserForm(userFormName, formCode, designerStorage);
                Console.WriteLine($"UserForm \"{userFormName}\" added to destination workbook at index {addedIndex}.");

                // -------------------------------------------------------------
                // Save the destination workbook as a macro‑enabled file.
                // -------------------------------------------------------------
                destWorkbook.Save(destinationPath, SaveFormat.Xlsm);
                Console.WriteLine($"Destination workbook saved successfully to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
