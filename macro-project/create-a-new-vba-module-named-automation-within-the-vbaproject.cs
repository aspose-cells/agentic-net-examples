// Title: Create and add a VBA class module named Automation to a macro-enabled .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically add a VBA class module to an .xlsm file with Aspose.Cells in C# | Aspose.Cells C# create macro-enabled workbook and insert VBA module | C# sample code for adding a VBA module named Automation using Aspose.Cells VbaProject | initialize VbaProject in Aspose.Cells before adding modules | save workbook as .xlsm after adding VBA code with Aspose.Cells .NET
// Tags: add VBA class module using Aspose.Cells | create macro-enabled .xlsm workbook in C# | initialize VbaProject when null Aspose.Cells | save workbook as .xlsm with VBA code Aspose.Cells | Aspose.Cells VbaProject module addition example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaAutomation
{
    // The C# program creates an empty workbook, ensures a VbaProject exists by temporarily saving and reloading the file as .xlsm, adds a new class module called "Automation" with sample VBA code, and saves the macro-enabled workbook to the desktop, handling any errors that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty workbook with a default worksheet)
                Workbook workbook = new Workbook();

                // Ensure the workbook has a VBA project.
                // In some cases the VbaProject property may be null until the workbook is saved as a macro‑enabled file.
                if (workbook.VbaProject == null)
                {
                    const string tempPath = "temp.xlsm";
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                // Add a new VBA module named "Automation"
                // Using Class type – you can also use Procedural if preferred.
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "Automation");

                // Retrieve the newly added module
                VbaModule automationModule = vbaProject.Modules[moduleIndex];

                // Optional: add some sample VBA code to the module
                automationModule.Codes =
@"Sub AutomationMacro()
    MsgBox ""Automation module created successfully!""
End Sub";

                // Define output path (you can change this location as needed)
                string outputPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "AutomationModule.xlsm");

                // Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"VBA module \"Automation\" has been added and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the VBA module:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
