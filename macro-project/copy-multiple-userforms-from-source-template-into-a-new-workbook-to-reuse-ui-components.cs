// Title: Copy multiple VBA UserForms from a macro‑enabled Excel workbook to a new .xlsm workbook with Aspose.Cells for .NET
// Common Searches: C# copy VBA UserForms from one .xlsm file to another using Aspose.Cells | How to transfer designer modules (UserForms) between macro‑enabled workbooks in .NET | Aspose.Cells VbaProject AddUserForm example for cloning UserForms | Retrieve and copy .frx designer storage with Aspose.Cells in C# | Programmatically duplicate Excel UserForms across workbooks using Aspose.Cells
// Tags: Aspose.Cells duplicate VBA UserForms | VbaProject AddUserForm API | move VBA designer modules .xlsm | clone Excel UserForms C# | extract .frx storage Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CopyUserFormsDemo
{
    // The sample loads a source macro‑enabled workbook, iterates its VbaProject to locate Designer‑type modules (UserForms), extracts each form's code and binary .frx storage, adds the forms to a new workbook's VbaProject using AddUserForm, and saves the result as a new .xlsm file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source workbook (must be a macro‑enabled file, e.g., .xlsm)
        /// args[1] - Path where the destination workbook will be saved (will be created as .xlsm)
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: CopyUserFormsDemo <sourceWorkbookPath> <destinationWorkbookPath>");
                return;
            }

            string sourcePath = args[0];
            string destPath = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file not found at '{sourcePath}'.");
                return;
            }

            try
            {
                // Load the source workbook (must be macro‑enabled to contain VBA)
                Workbook sourceWb = new Workbook(sourcePath);
                VbaProject sourceVba = sourceWb.VbaProject;

                // Create a new workbook that will receive the copied UserForms
                Workbook destWb = new Workbook();
                VbaProject destVba = destWb.VbaProject;

                // Iterate over all modules in the source VBA project
                foreach (VbaModule srcModule in sourceVba.Modules)
                {
                    // We are interested only in Designer modules (UserForms)
                    if (srcModule.Type == VbaModuleType.Designer)
                    {
                        string formName = srcModule.Name;
                        string formCode = srcModule.Codes ?? string.Empty;

                        // Retrieve the binary designer storage (.frx data). May be null if not present.
                        byte[] designerStorage = sourceVba.Modules.GetDesignerStorage(formName);

                        // Add the UserForm to the destination VBA project
                        int addedIndex = destVba.Modules.AddUserForm(formName, formCode, designerStorage);
                        Console.WriteLine($"Copied UserForm '{formName}' (index {addedIndex}) to destination workbook.");
                    }
                }

                // Save the destination workbook as a macro‑enabled file
                destWb.Save(destPath, SaveFormat.Xlsm);
                Console.WriteLine($"Destination workbook saved successfully to '{destPath}'.");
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
