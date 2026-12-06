// Title: Create a macro‑enabled XLSM workbook with an Automation VBA class module using Aspose.Cells for .NET (C#)
// Common Searches: C# how to add a VBA class module named Automation to an XLSM workbook with Aspose.Cells | Aspose.Cells .NET generate macro‑enabled Excel file and embed VBA code programmatically | Add VBA module to workbook and save as XLSM using Aspose.Cells in C# example
// Tags: Aspose.Cells VBA class module insertion | macro-enabled XLSM creation with embedded VBA | programmatic VBA code embedding in Excel using Aspose.Cells | VbaProject manipulation in C# Aspose.Cells | save workbook as XLSM with VBA using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaAutomation
{
    // The C# program creates a new Workbook, accesses its VbaProject, adds a class module called "Automation" containing a simple VBA subroutine, and saves the file as a macro‑enabled XLSM workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine output file path
            string outputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                outputPath = args[0];
            }
            else
            {
                // Default to the current directory with a fixed file name
                outputPath = Path.Combine(Directory.GetCurrentDirectory(), "AutomationModule.xlsm");
            }

            try
            {
                // 1. Create a new workbook (empty workbook has a VbaProject ready for use)
                Workbook workbook = new Workbook();

                // 2. Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    // This should not happen because Workbook always creates a VbaProject instance,
                    // but guard against unexpected nulls.
                    throw new InvalidOperationException("Failed to obtain VbaProject from the workbook.");
                }

                // 3. Add a new VBA module named "Automation"
                // Choose Class module type; you can change to Procedural if desired.
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "Automation");
                VbaModule automationModule = vbaProject.Modules[moduleIndex];

                // 4. Optionally, add some VBA code to the new module
                automationModule.Codes = 
@"Public Sub RunAutomation()
    MsgBox ""Automation module loaded successfully!""
End Sub";

                // 5. Save the workbook as a macro‑enabled file (XLSM)
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with VBA module \"Automation\" saved successfully to:");
                Console.WriteLine(outputPath);
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them
                Console.Error.WriteLine("An error occurred while creating the VBA module:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.ExitCode = 1;
            }
        }
    }
}
