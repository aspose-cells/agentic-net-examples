// Title: Copy VBA UserForm DesignerStorage from a template .xlsm workbook to another workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy VBA UserForm from template .xlsm to new workbook | How to transfer UserForm .frx designer storage with Aspose.Cells .NET | Preserve UserForm layout when cloning macro-enabled Excel files using Aspose.Cells | Add UserForm module to target workbook via VbaProject in C# | Copy DesignerStorage of a UserForm between two .xlsm workbooks with Aspose.Cells
// Tags: copy VBA UserForm designer storage Aspose.Cells | transfer .frx data between .xlsm workbooks | add UserForm to target workbook VbaProject | macro-enabled workbook VBA module cloning C# | preserve UserForm layout Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsUserFormCopy
{
    // The example loads a template .xlsm workbook, checks for a VBA project, iterates its modules to locate Designer‑type (UserForm) modules, extracts each form's binary designer storage, and adds the forms with their code to a new target workbook's VBA project before saving the result as a macro‑enabled file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template (source) and target workbooks.
            // Adjust these paths as needed for your environment.
            string templatePath = "Template.xlsm";
            string targetPath = "Target.xlsm";

            // Verify that the template file exists.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template workbook not found at '{templatePath}'.");
                return;
            }

            try
            {
                // Load the template workbook which contains the UserForm.
                Workbook templateWorkbook = new Workbook(templatePath);
                VbaProject templateVba = templateWorkbook.VbaProject;

                if (templateVba == null)
                {
                    Console.WriteLine("The template workbook does not contain a VBA project. Nothing to copy.");
                    return;
                }

                // Create a new workbook that will receive the copied UserForm.
                // The workbook is created as a macro‑enabled workbook (Xlsm) by saving with SaveFormat.Xlsm later.
                Workbook targetWorkbook = new Workbook();

                // Access (or create) the VBA project in the target workbook.
                VbaProject targetVba = targetWorkbook.VbaProject;

                // Iterate through all VBA modules in the template workbook.
                foreach (VbaModule module in templateVba.Modules)
                {
                    // We are interested only in Designer modules (UserForms).
                    if (module.Type == VbaModuleType.Designer)
                    {
                        string formName = module.Name;
                        string formCode = module.Codes ?? string.Empty;

                        // Retrieve the binary designer storage (.frx data) for the UserForm.
                        byte[] designerStorage = templateVba.Modules.GetDesignerStorage(formName);

                        if (designerStorage == null || designerStorage.Length == 0)
                        {
                            Console.WriteLine($"Warning: Designer storage for UserForm '{formName}' is missing. Skipping this form.");
                            continue;
                        }

                        // Insert the UserForm into the target workbook's VBA project.
                        // AddUserForm returns the index of the newly added module.
                        int addedIndex = targetVba.Modules.AddUserForm(formName, formCode, designerStorage);
                        Console.WriteLine($"Successfully copied UserForm '{formName}' to target workbook (module index {addedIndex}).");
                    }
                }

                // Save the target workbook as a macro‑enabled file.
                targetWorkbook.Save(targetPath, SaveFormat.Xlsm);
                Console.WriteLine($"Target workbook saved successfully to '{targetPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
