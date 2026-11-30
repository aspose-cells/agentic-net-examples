// Title: Create a macro‑enabled XLSM workbook with a VBA class module using Aspose.Cells for .NET (C#)
// Common Searches: how to add a VBA class module to a workbook and save as XLSM with Aspose.Cells C# | Aspose.Cells VbaProject save macro‑enabled Excel file example in .NET | C# code to create an XLSM file containing VBA macro using Aspose.Cells | saving workbook with VBA code as macro‑enabled file using Aspose.Cells SaveFormat.Xlsm | generate Excel macro‑enabled workbook programmatically with Aspose.Cells for .NET
// Tags: add VBA class module Aspose.Cells VbaProject | save workbook as XLSM Aspose.Cells SaveFormat | create macro-enabled Excel file C# Aspose.Cells | VbaProject.Modules.Add usage example | export workbook with VBA macro .NET | Aspose.Cells macro-enabled file generation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaDemo
{
    // The sample creates a new Workbook, accesses its VbaProject, adds a class module named "MyMacroModule" containing a simple VBA Sub, and then saves the workbook as a macro‑enabled XLSM file on the desktop using SaveFormat.Xlsm, with error handling for licensing and I/O issues.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the resulting XLSM file will be saved
                string outputPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "WorkbookWithVba.xlsm");

                // -----------------------------------------------------------------
                // 1. Create a new workbook (empty workbook with a default worksheet)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // -----------------------------------------------------------------
                // 2. Access the VBA project of the workbook.
                //    The VbaProject property is read‑only but it is instantiated
                //    automatically when you add a module.
                // -----------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;

                // -----------------------------------------------------------------
                // 3. Add a new VBA module (class module in this example)
                // -----------------------------------------------------------------
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "MyMacroModule");

                // Retrieve the newly added module
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // -----------------------------------------------------------------
                // 4. Set the VBA source code for the module.
                //    The code must be a valid VBA procedure or function.
                // -----------------------------------------------------------------
                vbaModule.Codes =
@"Sub ShowMessage()
    MsgBox ""Hello from Aspose.Cells VBA!""
End Sub";

                // -----------------------------------------------------------------
                // 5. Save the workbook as a macro‑enabled file (XLSM).
                //    Using SaveFormat.Xlsm ensures that the VBA project is persisted.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., licensing, file I/O) will be reported here.
                Console.Error.WriteLine("An error occurred while creating the XLSM file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
