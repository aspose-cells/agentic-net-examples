// Title: Create a macro‑enabled XLSM workbook and insert a standard VBA module using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add a standard VBA module to a new XLSM file | How to generate a macro‑enabled Excel workbook with VBA code using Aspose.Cells .NET | Saving VBA procedures in an XLSM workbook with Aspose.Cells C# example | Insert VBA macro into XLSM using Aspose.Cells API in C# | Aspose.Cells create workbook, access VbaProject, add procedural module
// Tags: create macro-enabled XLSM workbook Aspose.Cells | add procedural VBA module Aspose.Cells VbaProject | set VBA code VbaModule C# | save workbook as Xlsm format Aspose.Cells | Aspose.Cells VBA project manipulation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaDemo
{
    // The example creates an empty Workbook, accesses its VbaProject, adds a procedural VBA module named "DemoModule", assigns simple macro code to the module, and saves the workbook as a macro‑enabled XLSM file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting XLSM file will be saved.
            // Adjust the folder as needed; here we use the current directory.
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "DemoWorkbook.xlsm");

            try
            {
                // 1. Create a new, empty workbook.
                Workbook workbook = new Workbook();

                // 2. Access the VBA project associated with the workbook.
                // The VbaProject property is always available; it will be empty until a macro-enabled format is saved.
                VbaProject vbaProject = workbook.VbaProject;

                // 3. Add a new VBA module of type Procedural (standard module) named "DemoModule".
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");

                // 4. Retrieve the newly added module.
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // 5. Set the VBA code for the module.
                // This example creates a simple macro that shows a message box.
                vbaModule.Codes =
@"Sub ShowWelcome()
    MsgBox ""Welcome to Aspose.Cells VBA!"" 
End Sub";

                // 6. Save the workbook in macro‑enabled format (XLSM).
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook successfully created and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., licensing, file I/O) will be reported here.
                Console.Error.WriteLine("An error occurred while creating the XLSM workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
