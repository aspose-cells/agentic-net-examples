// Title: Copy a specific VBA macro and its DesignerStorage from a template XLSM workbook to another workbook using Aspose.Cells for .NET (C#)
// Common Searches: asp.net copy VBA macro InitializeReport from one XLSM to another with Aspose.Cells | how to transfer a VBA module and its DesignerStorage between macro-enabled workbooks in C# | Aspose.Cells programmatically add a VBA module preserving UserForm designer storage | C# code to copy a VBA macro from a template workbook to a target workbook using VbaProject API | save workbook as Xlsm after inserting VBA module with Aspose.Cells
// Tags: copy VBA module Aspose.Cells C# | transfer DesignerStorage VbaProject | add VBA module to macro-enabled workbook | save workbook as Xlsm with macro | retrieve VBA code from template workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CopyMacroDemo
{
    // The example loads a template XLSM file, finds the VBA module that contains the InitializeReport macro, extracts its source code and any DesignerStorage, then loads a target workbook, creates or accesses its VBA project, adds a new module with the same name and type, copies the macro code and DesignerStorage, and finally saves the result as a macro‑enabled XLSM file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source (template) and destination workbooks.
            // Adjust these paths as needed or pass them via command‑line arguments.
            string templatePath = "TemplateWithMacro.xlsm";
            string targetPath   = "TargetWorkbook.xlsm";
            string outputPath   = "TargetWorkbook_WithMacro.xlsm";

            // Validate input files.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template workbook not found: {templatePath}");
                return;
            }

            if (!File.Exists(targetPath))
            {
                Console.WriteLine($"Target workbook not found: {targetPath}");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the template workbook that contains the macro.
                // ------------------------------------------------------------
                Workbook templateWb = new Workbook(templatePath);
                VbaProject templateVba = templateWb.VbaProject;

                if (templateVba == null || templateVba.Modules.Count == 0)
                {
                    Console.WriteLine("The template workbook does not contain a VBA project or any modules.");
                    return;
                }

                // ------------------------------------------------------------
                // 2. Locate the module that defines the macro "InitializeReport".
                // ------------------------------------------------------------
                VbaModule sourceModule = null;
                foreach (VbaModule mod in templateVba.Modules)
                {
                    // The macro name is searched inside the module's source code.
                    if (!string.IsNullOrEmpty(mod.Codes) && mod.Codes.Contains("InitializeReport"))
                    {
                        sourceModule = mod;
                        break;
                    }
                }

                if (sourceModule == null)
                {
                    Console.WriteLine("Macro 'InitializeReport' was not found in any module of the template workbook.");
                    return;
                }

                // Retrieve Designer storage (binary data) for the module, if it exists.
                // Designer storage is used for UserForms and other designer‑related data.
                byte[] designerStorage = templateVba.Modules.GetDesignerStorage(sourceModule.Name);

                // ------------------------------------------------------------
                // 3. Load the target workbook where the macro will be copied.
                // ------------------------------------------------------------
                Workbook targetWb = new Workbook(targetPath);
                VbaProject targetVba = targetWb.VbaProject;

                // Ensure the target workbook is macro‑enabled (XLSM). If it was an XLSX,
                // Aspose.Cells will automatically create a VBA project when we add a module.
                if (targetVba == null)
                {
                    Console.WriteLine("Target workbook does not have a VBA project. Creating a new one.");
                    // Accessing the property forces creation of an empty VBA project.
                    targetVba = targetWb.VbaProject;
                }

                // ------------------------------------------------------------
                // 4. Add a new module to the target workbook with the same name and type.
                // ------------------------------------------------------------
                int newModuleIndex = targetVba.Modules.Add(sourceModule.Type, sourceModule.Name);
                VbaModule targetModule = targetVba.Modules[newModuleIndex];

                // Copy the VBA source code.
                targetModule.Codes = sourceModule.Codes;

                // ------------------------------------------------------------
                // 5. Copy Designer storage (if any) to the target workbook.
                // ------------------------------------------------------------
                if (designerStorage != null && designerStorage.Length > 0)
                {
                    // AddDesignerStorage replaces any existing storage with the same name.
                    targetVba.Modules.AddDesignerStorage(sourceModule.Name, designerStorage);
                }

                // ------------------------------------------------------------
                // 6. Save the modified target workbook as a macro‑enabled file.
                // ------------------------------------------------------------
                targetWb.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Macro 'InitializeReport' successfully copied to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
