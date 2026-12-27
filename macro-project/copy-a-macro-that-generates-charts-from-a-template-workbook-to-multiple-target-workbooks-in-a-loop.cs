using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroCopy
{
    class Program
    {
        /// <summary>
        /// Copies all VBA modules (including standard, class, designer, and userform modules) 
        /// from a source workbook (template) to a destination workbook.
        /// </summary>
        /// <param name="source">Workbook that contains the macro to be copied.</param>
        /// <param name="dest">Workbook that will receive the macro.</param>
        private static void CopyVbaModules(Workbook source, Workbook dest)
        {
            // Ensure both workbooks have a VBA project (the destination will be saved as .xlsm later)
            VbaProject srcProject = source.VbaProject;
            VbaProject dstProject = dest.VbaProject;

            // Iterate through each module in the source project
            foreach (VbaModule srcModule in srcProject.Modules)
            {
                // Add a new module of the same type and name to the destination project
                int newIndex = dstProject.Modules.Add(srcModule.Type, srcModule.Name);
                VbaModule dstModule = dstProject.Modules[newIndex];

                // Copy the VBA source code
                dstModule.Codes = srcModule.Codes;

                // If the module is a Designer (userform) we also need to copy its binary storage
                if (srcModule.Type == VbaModuleType.Designer)
                {
                    byte[] designerData = srcProject.Modules.GetDesignerStorage(srcModule.Name);
                    if (designerData != null && designerData.Length > 0)
                    {
                        dstProject.Modules.AddDesignerStorage(srcModule.Name, designerData);
                    }
                }
            }
        }

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – adjust these paths to match your environment.
            // -----------------------------------------------------------------
            // Path to the macro‑enabled template workbook (must be .xlsm)
            string templatePath = @"TemplateWithChartMacro.xlsm";

            // Folder that contains the target workbooks (they can be .xlsx or .xlsm)
            string targetFolder = @"TargetWorkbooks";

            // Output folder where the modified workbooks will be saved
            string outputFolder = @"OutputWorkbooks";

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // Validate template file existence
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template workbook not found: {templatePath}");
                return;
            }

            // Load the template workbook once (contains the macro)
            Workbook templateWorkbook = new Workbook(templatePath);

            // Get all files in the target folder with Excel extensions
            string[] targetFiles = Directory.GetFiles(targetFolder, "*.*", SearchOption.TopDirectoryOnly);
            string[] excelExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb" };

            foreach (string targetPath in targetFiles)
            {
                if (Array.IndexOf(excelExtensions, Path.GetExtension(targetPath).ToLower()) < 0)
                    continue; // skip non‑Excel files

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(targetPath)}");

                    // Load the target workbook
                    Workbook targetWorkbook = new Workbook(targetPath);

                    // Copy VBA modules from the template to the target workbook
                    CopyVbaModules(templateWorkbook, targetWorkbook);

                    // Determine output file name – always save as macro‑enabled .xlsm
                    string outputFileName = Path.GetFileNameWithoutExtension(targetPath) + "_WithMacro.xlsm";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Save the modified workbook as .xlsm to preserve the macro
                    targetWorkbook.Save(outputPath, SaveFormat.Xlsm);

                    Console.WriteLine($"Saved macro‑enabled workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{targetPath}': {ex.Message}");
                }
            }

            Console.WriteLine("Macro copy operation completed.");
        }
    }
}