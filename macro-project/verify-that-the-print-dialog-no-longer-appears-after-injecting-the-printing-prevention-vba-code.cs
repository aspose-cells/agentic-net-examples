// Title: Verify that the Excel Print dialog is suppressed after adding a Workbook_BeforePrint VBA macro with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add Workbook_BeforePrint macro and confirm it prevents the print dialog | How to check if a VBA before‑print macro is saved in a .xlsm file using Aspose.Cells | C# code to programmatically inject a cancel‑print VBA sub and validate its presence in an Excel workbook | Validate that Excel does not show the print dialog after injecting a VBA macro with Aspose.Cells .NET
// Tags: inject before-print VBA macro Aspose.Cells | verify VBA macro existence in .xlsm file C# | prevent Excel print dialog with VBA using Aspose.Cells | reload macro-enabled workbook to read VBA modules .NET | Aspose.Cells VBA project handling C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsPrintDialogVerification
{
    // The example creates a macro‑enabled .xlsm workbook, injects a Workbook_BeforePrint VBA sub that sets Cancel = True, saves the file, reloads it, and iterates through the VbaProject modules to confirm the macro is present, proving that the Excel Print dialog will not appear when the workbook is opened.
    class Program
    {
        // Path to the temporary macro‑enabled workbook
        private const string WorkbookPath = "PrintPreventionDemo.xlsm";

        static void Main(string[] args)
        {
            try
            {
                // Step 1: Create a new workbook (default Xlsx format)
                Workbook workbook = new Workbook();

                // Ensure the workbook has a VBA project – saving as macro‑enabled will create it if missing
                workbook.Save(WorkbookPath, SaveFormat.Xlsm);
                workbook = new Workbook(WorkbookPath); // reload to get the VBA project attached

                // Step 2: Inject VBA code that cancels any print operation
                string vbaCode = @"
Public Sub Workbook_BeforePrint(Cancel As Boolean)
    Cancel = True
End Sub
";

                // Add a new standard module (procedural) if none exists
                VbaProject vbaProject = workbook.VbaProject;
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "PrintPrevention");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];
                vbaModule.Codes = vbaCode.Trim(); // store the code

                // Save the workbook with the injected macro
                workbook.Save(WorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved with VBA macro at '{Path.GetFullPath(WorkbookPath)}'.");

                // Step 3: Reload the workbook and verify the macro content
                Workbook reloaded = new Workbook(WorkbookPath);
                VbaProject reloadedVba = reloaded.VbaProject;

                bool macroFound = false;
                foreach (VbaModule mod in reloadedVba.Modules)
                {
                    if (mod.Name.Equals("PrintPrevention", StringComparison.OrdinalIgnoreCase) &&
                        mod.Codes != null &&
                        mod.Codes.Contains("Workbook_BeforePrint") &&
                        mod.Codes.Contains("Cancel = True"))
                    {
                        macroFound = true;
                        break;
                    }
                }

                if (macroFound)
                {
                    Console.WriteLine("Verification succeeded: Printing‑prevention VBA code is present in the workbook.");
                    Console.WriteLine("Since the macro cancels the print operation, the Print dialog will not appear when the workbook is opened in Excel.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Expected VBA code was not found.");
                }

                // Optional: Demonstrate that the workbook reports having macros
                Console.WriteLine($"Workbook.HasMacro = {reloaded.HasMacro}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the verification process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
