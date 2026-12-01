// Title: Copy a VBA UserForm with a chart control from one .xlsm workbook to another using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy VBA UserForm with chart from source .xlsm to destination workbook | How to transfer a UserForm designer module between macro‑enabled Excel files using Aspose.Cells | C# code to add a VBA UserForm (including chart control) to an existing .xlsm workbook with Aspose.Cells | Move VBA UserForm from one macro‑enabled workbook to another programmatically in .NET | Aspose.Cells AddUserForm method example for copying UserForm between workbooks
// Tags: Aspose.Cells AddUserForm API | copy VBA UserForm designer module | transfer UserForm between macro-enabled Excel files | C# extract and add VBA UserForm storage | chart control in VBA UserForm migration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace TransferUserForm
{
    // The example loads a source macro‑enabled workbook, finds the Designer‑type VBA module that represents a UserForm with a chart, extracts its name, code, and binary designer storage, then loads or creates a destination workbook, ensures it has a VBA project, removes any existing module with the same name, adds the UserForm using AddUserForm, and saves the result as an .xlsm file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Input arguments
            // -----------------------------------------------------------------
            string sourcePath = args.Length > 0 ? args[0] : "SourceWithUserForm.xlsm";
            string destinationPath = args.Length > 1 ? args[1] : "Destination.xlsm";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // Load source workbook (must be macro‑enabled)
                // -----------------------------------------------------------------
                Workbook sourceWb = new Workbook(sourcePath);
                VbaProject sourceVba = sourceWb.VbaProject;
                VbaModuleCollection sourceModules = sourceVba.Modules;

                // -----------------------------------------------------------------
                // Locate the UserForm module in the source workbook
                // -----------------------------------------------------------------
                VbaModule sourceUserForm = null;
                foreach (VbaModule mod in sourceModules)
                {
                    // In Aspose.Cells a UserForm is represented by a Designer module
                    if (mod.Type == VbaModuleType.Designer)
                    {
                        sourceUserForm = mod;
                        break;
                    }
                }

                if (sourceUserForm == null)
                {
                    Console.WriteLine("No UserForm (Designer) module found in the source workbook.");
                    return;
                }

                string formName = sourceUserForm.Name;
                string formCode = sourceUserForm.Codes;
                byte[] designerStorage = sourceModules.GetDesignerStorage(formName);

                Console.WriteLine($"Found UserForm '{formName}' in source workbook.");
                Console.WriteLine($"Designer storage size: {(designerStorage == null ? 0 : designerStorage.Length)} bytes.");

                // -----------------------------------------------------------------
                // Load or create destination workbook
                // -----------------------------------------------------------------
                Workbook destWb;
                if (File.Exists(destinationPath))
                {
                    destWb = new Workbook(destinationPath);
                }
                else
                {
                    destWb = new Workbook(); // creates a new empty workbook
                }

                // Ensure the destination workbook has a VBA project
                VbaProject destVba = destWb.VbaProject;
                VbaModuleCollection destModules = destVba.Modules;

                // -----------------------------------------------------------------
                // Remove existing UserForm with the same name (if any)
                // -----------------------------------------------------------------
                try
                {
                    // Remove by name if it exists
                    destModules.Remove(formName);
                    Console.WriteLine($"Removed existing module named '{formName}' from destination workbook.");
                }
                catch (Exception)
                {
                    // Ignore if the module does not exist
                }

                // -----------------------------------------------------------------
                // Add the UserForm to the destination workbook
                // -----------------------------------------------------------------
                int addedIndex = destModules.AddUserForm(formName, formCode, designerStorage);
                Console.WriteLine($"UserForm '{formName}' added to destination workbook at index {addedIndex}.");

                // -----------------------------------------------------------------
                // Save the destination workbook as macro‑enabled (.xlsm)
                // -----------------------------------------------------------------
                destWb.Save(destinationPath, SaveFormat.Xlsm);
                Console.WriteLine($"Destination workbook saved successfully to: {destinationPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the transfer process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
