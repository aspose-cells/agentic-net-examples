// Title: Save a macro‑enabled XLSM workbook with VBA code and confirm macro persistence after reload using Aspose.Cells for .NET
// Common Searches: how to add a VBA module to an XLSM workbook and save it with Aspose.Cells in C# | verify that a VBA macro remains after saving and reopening a macro‑enabled file using Aspose.Cells | Aspose.Cells C# example for creating a temporary XLSM to initialize a VbaProject | check VBA module code persistence after reloading a workbook saved with Aspose.Cells | programmatically assign and persist macros in a macro‑enabled workbook with Aspose.Cells
// Tags: assign VBA code to macro-enabled workbook with Aspose.Cells | save workbook as XLSM macro file in C# | create VbaProject by temporary XLSM save Aspose.Cells | check macro module existence after reload Aspose.Cells | Aspose.Cells VBA persistence validation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsMacroDemo
{
    // The example creates a new Workbook, forces a VbaProject by temporarily saving and reloading as XLSM, adds a VBA class module named 'TestModule' containing a simple HelloWorld macro, saves the workbook as a macro‑enabled XLSM file, reopens it, and verifies that the module and its code are still present, confirming that macro assignments persist across saves.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define paths
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "MacroWorkbook.xlsm");
                string tempPath = Path.Combine(Path.GetTempPath(), "temp_macro.xlsm");

                // -------------------------------------------------
                // 1. Create a new workbook (initially non‑macro)
                // -------------------------------------------------
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 2. Ensure the workbook has a VBA project.
                //    Aspose.Cells creates a VBA project only for
                //    macro‑enabled files (XLSM). Save a temporary
                //    XLSM and reload it to obtain a VbaProject.
                // -------------------------------------------------
                if (workbook.VbaProject == null)
                {
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    // Clean up the temporary file
                    File.Delete(tempPath);
                }

                // -------------------------------------------------
                // 3. Add a VBA module and assign macro code
                // -------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "TestModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];
                vbaModule.Codes =
                    "Sub HelloWorld()\r\n" +
                    "    MsgBox \"Hello from VBA!\"\r\n" +
                    "End Sub";

                // -------------------------------------------------
                // 4. Save the workbook as a macro‑enabled file
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved with macro at: {outputPath}");

                // -------------------------------------------------
                // 5. Reopen the saved workbook
                // -------------------------------------------------
                Workbook reloadedWorkbook = new Workbook(outputPath);
                VbaProject reloadedVba = reloadedWorkbook.VbaProject;

                // -------------------------------------------------
                // 6. Verify that the macro persists
                // -------------------------------------------------
                bool macroFound = false;
                if (reloadedVba != null && reloadedVba.Modules.Count > 0)
                {
                    foreach (VbaModule mod in reloadedVba.Modules)
                    {
                        if (mod.Name.Equals("TestModule", StringComparison.OrdinalIgnoreCase) &&
                            mod.Codes.Contains("HelloWorld"))
                        {
                            macroFound = true;
                            Console.WriteLine($"Macro module '{mod.Name}' successfully persisted.");
                            Console.WriteLine("Macro code:");
                            Console.WriteLine(mod.Codes);
                            break;
                        }
                    }
                }

                Console.WriteLine(macroFound
                    ? "Verification succeeded: macro assignments persist after reload."
                    : "Verification failed: macro not found after reload.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
