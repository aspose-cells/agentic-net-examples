// Title: Copy VBA UserForm Designer Storage from a Template .xlsm Workbook to Another Workbook Using Aspose.Cells for .NET
// Common Searches: how to copy a VBA UserForm (designer storage) from one .xlsm file to another using Aspose.Cells in C# | Aspose.Cells C# add UserForm module with .frx data to a macro-enabled workbook | preserve UserForm layout when cloning macro-enabled Excel workbooks programmatically | copy only Designer type VBA modules between workbooks with Aspose.Cells VbaProject | C# code to transfer VBA UserForm designer storage between template and target workbooks
// Tags: copy VBA UserForm designer storage Aspose.Cells | add UserForm module with designer storage C# | transfer Designer VBA modules between .xlsm workbooks | Aspose.Cells VbaProject copy UserForm | preserve .frx binary data in macro-enabled workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CopyUserFormDesignerStorage
{
    // The example loads a macro‑enabled template workbook, extracts all Designer‑type VBA modules (UserForms) together with their binary .frx designer storage, and adds them to a target workbook—creating the target if needed—while handling name conflicts, then saves the result as an .xlsm file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template (source) and target workbooks.
            // Adjust these paths as needed for your environment.
            string templatePath = "Template.xlsm";
            string targetPath = "Target.xlsm";

            // Verify that the template workbook exists.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template workbook not found at \"{Path.GetFullPath(templatePath)}\".");
                return;
            }

            try
            {
                // Load the template workbook (must be macro-enabled to contain VBA).
                Workbook templateWb = new Workbook(templatePath);
                VbaProject templateVba = templateWb.VbaProject;
                VbaModuleCollection templateModules = templateVba.Modules;

                // Create (or load) the target workbook.
                // If the target file already exists we load it; otherwise we create a new workbook.
                Workbook targetWb;
                if (File.Exists(targetPath))
                {
                    targetWb = new Workbook(targetPath);
                }
                else
                {
                    targetWb = new Workbook(); // New workbook automatically contains a VBA project.
                }

                VbaProject targetVba = targetWb.VbaProject;
                VbaModuleCollection targetModules = targetVba.Modules;

                // Iterate through all modules in the template and copy only UserForm (Designer) modules.
                for (int i = 0; i < templateModules.Count; i++)
                {
                    VbaModule tmplModule = templateModules[i];

                    // UserForms are stored as Designer modules.
                    if (tmplModule.Type == VbaModuleType.Designer)
                    {
                        string formName = tmplModule.Name;
                        string formCode = tmplModule.Codes ?? string.Empty;

                        // Retrieve the binary designer storage (.frx data) for the form.
                        byte[] designerStorage = templateModules.GetDesignerStorage(formName);
                        if (designerStorage == null)
                        {
                            Console.WriteLine($"Warning: Designer storage for UserForm \"{formName}\" is null. Skipping this form.");
                            continue;
                        }

                        // Add the UserForm to the target workbook.
                        // If a form with the same name already exists, we first remove it to avoid duplicate errors.
                        int existingIndex = FindUserFormIndex(targetModules, formName);
                        if (existingIndex >= 0)
                        {
                            // Remove the existing module (Aspose.Cells does not provide a direct Remove method,
                            // so we replace it by adding a new one with a different name and then rename.)
                            // For simplicity, we will just add the new form with a suffix.
                            formName = formName + "_Copy";
                        }

                        int newIndex = targetModules.AddUserForm(formName, formCode, designerStorage);
                        Console.WriteLine($"UserForm \"{formName}\" copied successfully to target workbook at index {newIndex}.");
                    }
                }

                // Save the target workbook as a macro-enabled file.
                targetWb.Save(targetPath, SaveFormat.Xlsm);
                Console.WriteLine($"Target workbook saved to \"{Path.GetFullPath(targetPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static int FindUserFormIndex(VbaModuleCollection modules, string name)
        {
            for (int i = 0; i < modules.Count; i++)
            {
                VbaModule mod = modules[i];
                if (mod.Type == VbaModuleType.Designer && string.Equals(mod.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }
    }
}
