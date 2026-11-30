// Title: Copy all VBA macros, modules, and references from one XLSM workbook to another in C# with Aspose.Cells while preserving macro security
// Common Searches: C# copy VBA macros from one .xlsm file to another using Aspose.Cells | How to transfer VBA modules and references with Aspose.Cells in .NET | Preserve macro security settings when cloning a macro‑enabled workbook in C# | Aspose.Cells copy designer storage for UserForm VBA modules | Programmatically copy VBA project from source workbook to destination workbook
// Tags: Aspose.Cells copy VBA project C# | copy VBA modules Aspose.Cells | transfer VBA references Aspose.Cells | preserve macro security Aspose.Cells | clone macro-enabled XLSM workbook C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace MacroCopyDemo
{
    // The example loads a source macro‑enabled workbook, extracts its VbaProject, and then loads or creates a destination workbook. It clears any existing VBA content, copies all VBA references, each module (standard, class, and designer), and associated designer storage, and finally saves the destination as an XLSM file, ensuring that macro security settings are retained.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: source workbook path and destination workbook path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: MacroCopyDemo <source.xlsm> <destination.xlsm>");
                return;
            }

            string sourcePath = args[0];
            string destPath = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load source workbook (must be macro‑enabled)
                Workbook srcWorkbook = new Workbook(sourcePath);
                VbaProject srcVbaProject = srcWorkbook.VbaProject;

                // Load or create destination workbook
                Workbook destWorkbook;
                if (File.Exists(destPath))
                {
                    destWorkbook = new Workbook(destPath);
                }
                else
                {
                    destWorkbook = new Workbook(); // creates a new empty workbook
                }

                VbaProject destVbaProject = destWorkbook.VbaProject;

                // -----------------------------------------------------------------
                // Clear any existing VBA content in the destination workbook
                // -----------------------------------------------------------------
                destVbaProject.Modules.Clear();
                destVbaProject.References.Clear();

                // -----------------------------------------------------------------
                // Copy VBA references from source to destination (if any)
                // -----------------------------------------------------------------
                foreach (VbaProjectReference srcRef in srcVbaProject.References)
                {
                    // AddProjectRefrernce adds a reference to an external VBA project.
                    // Use the same name and lib IDs from the source reference.
                    // If the source reference does not expose lib IDs, add with empty strings.
                    string absoluteLibId = string.Empty;
                    string relativeLibId = string.Empty;

                    // Attempt to retrieve lib IDs via reflection as a fallback (optional)
                    var absProp = srcRef.GetType().GetProperty("AbsoluteLibId");
                    var relProp = srcRef.GetType().GetProperty("RelativeLibId");
                    if (absProp != null && relProp != null)
                    {
                        absoluteLibId = absProp.GetValue(srcRef) as string ?? string.Empty;
                        relativeLibId = relProp.GetValue(srcRef) as string ?? string.Empty;
                    }

                    destVbaProject.References.AddProjectRefrernce(srcRef.Name, absoluteLibId, relativeLibId);
                }

                // -----------------------------------------------------------------
                // Copy each VBA module (standard, class, designer, etc.)
                // -----------------------------------------------------------------
                foreach (VbaModule srcModule in srcVbaProject.Modules)
                {
                    // Add a new module of the same type and name to the destination project
                    int newIndex = destVbaProject.Modules.Add(srcModule.Type, srcModule.Name);
                    VbaModule destModule = destVbaProject.Modules[newIndex];

                    // Copy the source code (textual VBA)
                    destModule.Codes = srcModule.Codes;

                    // If the module is a Designer (UserForm), copy its designer storage as well
                    if (srcModule.Type == VbaModuleType.Designer)
                    {
                        byte[] designerData = srcVbaProject.Modules.GetDesignerStorage(srcModule.Name);
                        if (designerData != null && designerData.Length > 0)
                        {
                            destVbaProject.Modules.AddDesignerStorage(srcModule.Name, designerData);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // Save the destination workbook as a macro‑enabled file
                // -----------------------------------------------------------------
                destWorkbook.Save(destPath, SaveFormat.Xlsm);
                Console.WriteLine($"Successfully copied macros from \"{sourcePath}\" to \"{destPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying macros:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
