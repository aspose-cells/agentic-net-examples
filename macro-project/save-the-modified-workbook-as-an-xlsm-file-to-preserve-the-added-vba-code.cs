// Title: Create a macro‑enabled XLSM workbook with VBA code using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to add a VBA module and save as .xlsm | Saving workbook with embedded VBA macros to XLSM using Aspose.Cells .NET | Aspose.Cells .NET preserve VBA code when exporting to macro‑enabled Excel file | Programmatically create VBA procedure in Aspose.Cells and generate XLSM | Aspose.Cells SaveFormat.Xlsm example for adding VBA module in C#
// Tags: Aspose.Cells add VBA module C# | Aspose.Cells export to macro-enabled XLSM | VbaProject API usage Aspose.Cells | preserve VBA macros during Excel save .NET | create macro-enabled workbook programmatically

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example creates an empty Workbook, accesses its VbaProject, adds a procedural VBA module named "MyModule" containing a simple Sub routine, and then saves the workbook as a macro‑enabled XLSM file using SaveFormat.Xlsm, ensuring the VBA code is retained.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Access the VBA project associated with the workbook
            VbaProject vbaProject = workbook.VbaProject;

            // Add a new procedural (standard) VBA module named "MyModule"
            int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "MyModule");

            // Retrieve the newly added module
            VbaModule vbaModule = vbaProject.Modules[moduleIndex];

            // Set VBA code for the module
            vbaModule.Codes = 
                "Sub ShowMessage()\r\n" +
                "    MsgBox \"Hello from VBA!\"\r\n" +
                "End Sub";

            // Determine an output path (current directory)
            string outputPath = Path.Combine(Environment.CurrentDirectory, "WorkbookWithVba.xlsm");

            // Save the workbook as a macro‑enabled file (XLSM) to preserve the VBA code
            workbook.Save(outputPath, SaveFormat.Xlsm);

            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}
