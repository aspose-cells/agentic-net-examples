// Title: Create, save, and reload a macro‑enabled XLSM workbook with VBA code using Aspose.Cells for .NET
// Common Searches: how to add a VBA module to a new workbook and save it as .xlsm with Aspose.Cells in C# | Aspose.Cells .NET example for persisting VBA macros after saving an XLSM file | C# code to verify that a VBA macro remains in a workbook after reopening with Aspose.Cells | saving and loading macro‑enabled Excel files using Aspose.Cells VbaProject API | assign VBA code to a procedural module and check persistence in Aspose.Cells
// Tags: add VBA module Aspose.Cells C# | save macro-enabled XLSM workbook Aspose.Cells | reload workbook verify VBA persistence Aspose.Cells | VbaProject module handling Aspose.Cells .NET | assign VBA code to procedural module Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroPersistenceDemo
{
    // The sample creates a new Workbook, adds a procedural VBA module named "DemoModule" with a simple Sub, saves the file as a macro‑enabled XLSM using Aspose.Cells, then reloads the file, accesses its VbaProject, locates the module by name, and compares the persisted code with the original to confirm that the macro was saved and restored correctly.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (use the system temporary folder to avoid permission issues)
            string tempFolder = Path.GetTempPath();
            string macroWorkbookPath = Path.Combine(tempFolder, "MacroDemoWorkbook.xlsm");

            // The VBA code we will assign to a module
            const string vbaCode = 
@"Sub ShowMessage()
    MsgBox ""Hello from Aspose.Cells VBA!""
End Sub";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add a VBA module
                // -------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure the workbook has a VBA project (saving as macro-enabled will create it if missing)
                // Adding a module will also create a project automatically.
                VbaProject vbaProject = workbook.VbaProject;

                // Add a standard procedural module named "DemoModule"
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Assign the VBA code to the module
                vbaModule.Codes = vbaCode;

                // Save the workbook as a macro‑enabled file (Xlsm)
                workbook.Save(macroWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved with macro at: {macroWorkbookPath}");

                // -------------------------------------------------
                // 2. Reopen the saved workbook and verify macro persistence
                // -------------------------------------------------
                Workbook reopenedWorkbook = new Workbook(macroWorkbookPath);

                // Access the VBA project of the reopened workbook
                VbaProject reopenedVbaProject = reopenedWorkbook.VbaProject;

                // Verify that at least one module exists
                if (reopenedVbaProject == null || reopenedVbaProject.Modules.Count == 0)
                {
                    Console.WriteLine("ERROR: No VBA project or modules were found after reopening the workbook.");
                    return;
                }

                // Retrieve the module we added earlier (by name)
                VbaModule reopenedModule = null;
                foreach (VbaModule mod in reopenedVbaProject.Modules)
                {
                    if (mod.Name.Equals("DemoModule", StringComparison.OrdinalIgnoreCase))
                    {
                        reopenedModule = mod;
                        break;
                    }
                }

                if (reopenedModule == null)
                {
                    Console.WriteLine("ERROR: The expected VBA module 'DemoModule' was not found after reopening.");
                    return;
                }

                // Compare the code content
                bool codeMatches = string.Equals(reopenedModule.Codes, vbaCode, StringComparison.Ordinal);
                Console.WriteLine($"Module name: {reopenedModule.Name}");
                Console.WriteLine($"Module type: {reopenedModule.Type}");
                Console.WriteLine($"Macro code persisted: {(codeMatches ? "YES" : "NO")}");

                if (!codeMatches)
                {
                    Console.WriteLine("Original code:");
                    Console.WriteLine(vbaCode);
                    Console.WriteLine("Persisted code:");
                    Console.WriteLine(reopenedModule.Codes);
                }
                else
                {
                    Console.WriteLine("The VBA macro was successfully saved and restored.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup: delete the temporary file
                // Uncomment the following line if you want to remove the file after the demo
                // File.Delete(macroWorkbookPath);
            }
        }
    }
}
