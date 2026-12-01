// Title: Generate a macro‑enabled XLSM workbook and insert a standard VBA module using Aspose.Cells for .NET (C#)
// Common Searches: how to create an XLSM file with a VBA module using Aspose.Cells C# | Aspose.Cells .NET add standard VBA module to new workbook | save workbook as macro enabled XLSM with embedded VBA code in C# | C# example for adding procedural VBA module via Aspose.Cells VbaProject | Aspose.Cells API to programmatically insert VBA code into an XLSM workbook
// Tags: Aspose.Cells create macro enabled workbook | add VBA module Aspose.Cells .NET | VbaProject.Modules.Add procedural module | assign VBA code to VbaModule | save workbook as Xlsm with VBA | C# Aspose.Cells VBA automation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaDemo
{
    // The sample creates an empty Workbook, accesses its VbaProject, adds a procedural module named "DemoModule", injects a simple Sub ShowMessage VBA routine, and saves the file as a macro‑enabled XLSM workbook using SaveFormat.Xlsm, with error handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty workbook)
                Workbook workbook = new Workbook();

                // Access the VBA project of the workbook
                VbaProject vbaProject = workbook.VbaProject;

                // Add a new VBA module of type Procedural (standard module) with a custom name
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");

                // Retrieve the newly added module
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Define VBA code to be placed in the module
                string vbaCode = 
                    "Sub ShowMessage()\r\n" +
                    "    MsgBox \"Hello from Aspose.Cells VBA!\"\r\n" +
                    "End Sub";

                // Assign the code to the module
                vbaModule.Codes = vbaCode;

                // Determine output path (current directory)
                string outputFileName = "DemoWorkbook.xlsm";
                string outputPath = Path.Combine(Environment.CurrentDirectory, outputFileName);

                // Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the XLSM workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
