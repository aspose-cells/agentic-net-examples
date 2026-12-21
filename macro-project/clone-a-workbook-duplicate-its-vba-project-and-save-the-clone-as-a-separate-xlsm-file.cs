// Title: How to clone an .xlsm workbook and preserve its VBA project using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells copy .xlsm workbook and keep VBA macros in C# | clone Excel file with VBA project using Aspose.Cells .NET | C# code to duplicate VBA modules when copying an Excel workbook | save cloned workbook as macro‑enabled file with SaveFormat.Xlsm in Aspose.Cells | preserve VBA references while cloning an Excel workbook in .NET
// Tags: clone workbook with VBA Aspose.Cells | duplicate VBA project in XLSM using Aspose.Cells | copy VBA modules VbaProject Aspose.Cells | preserve VBA references Aspose.Cells | add designer storage for UserForm modules Aspose.Cells | save macro‑enabled workbook SaveFormat.Xlsm

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CloneWorkbookWithVba
{
    // The example loads a macro‑enabled .xlsm workbook, creates a new workbook, copies the source content, duplicates the entire VBA project—including modules, designer storage for UserForms, and project references—and saves the clone as a separate .xlsm file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook (must be a macro‑enabled file, e.g. .xlsm)
            string sourcePath = args.Length > 0 ? args[0] : "SourceWorkbook.xlsm";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook srcWorkbook = new Workbook(sourcePath);

                // Create a new workbook and copy the source workbook into it
                Workbook cloneWorkbook = new Workbook();
                cloneWorkbook.Copy(srcWorkbook);

                // Duplicate the VBA project (modules, designer storage, references)
                VbaProject srcVba = srcWorkbook.VbaProject;
                VbaProject cloneVba = cloneWorkbook.VbaProject;

                if (srcVba != null && cloneVba != null)
                {
                    // Copy VBA modules
                    foreach (VbaModule srcModule in srcVba.Modules)
                    {
                        try
                        {
                            int newIndex = cloneVba.Modules.Add(srcModule.Type, srcModule.Name);
                            VbaModule cloneModule = cloneVba.Modules[newIndex];
                            cloneModule.Codes = srcModule.Codes;

                            // Copy designer storage for UserForm modules
                            if (srcModule.Type == VbaModuleType.Designer)
                            {
                                byte[] designerData = srcVba.Modules.GetDesignerStorage(srcModule.Name);
                                if (designerData != null && designerData.Length > 0)
                                {
                                    cloneVba.Modules.AddDesignerStorage(srcModule.Name, designerData);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Warning: Failed to copy module \"{srcModule.Name}\": {ex.Message}");
                        }
                    }

                    // Copy VBA references
                    foreach (VbaProjectReference srcRef in srcVba.References)
                    {
                        try
                        {
                            // Use the non‑obsolete method to add a reference
                            cloneVba.References.AddProjectReferernce(srcRef.Name, "", "");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Warning: Failed to copy reference \"{srcRef.Name}\": {ex.Message}");
                        }
                    }
                }
                else
                {
                    Console.WriteLine("Warning: Source workbook does not contain a VBA project. The clone will be saved without VBA.");
                }

                // Determine output path
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(sourcePath) ?? Directory.GetCurrentDirectory(),
                    Path.GetFileNameWithoutExtension(sourcePath) + "_Clone.xlsm");

                // Save the cloned workbook as a macro‑enabled file
                try
                {
                    cloneWorkbook.Save(outputPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Clone saved successfully to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving clone workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while cloning the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
