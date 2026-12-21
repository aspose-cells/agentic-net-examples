// Title: How to add a registered type library (e.g., stdole) to a VBA project in a macro‑enabled Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add stdole type library to VBA project in .xlsm workbook | using VbaProject.References.AddRegisteredReference to include a registered reference in an Excel macro file | programmatically add a registered VBA reference with Aspose.Cells .NET API | how to attach a COM type library to a VBA project in a macro‑enabled workbook using C# | Aspose.Cells example for adding a registered reference to a VBA project
// Tags: Aspose.Cells VbaProject.AddRegisteredReference method | register COM type library in Excel VBA project using .NET | insert stdole library into macro-enabled workbook via Aspose.Cells | C# code to add VBA reference to .xlsm file | automate VBA project references with Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example creates an empty workbook, saves it as an .xlsm file to generate a VBA project, reloads the workbook, accesses its VbaProject, and calls VbaProject.References.AddRegisteredReference to add the stdole type library using its libid. The workbook is then saved with the new reference and the temporary file is cleaned up.
class Program
{
    static void Main()
    {
        // Paths for temporary and final workbooks
        string tempPath = Path.Combine(Path.GetTempPath(), "temp_vba_project.xlsm");
        string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaProjectWithReference.xlsm");

        try
        {
            // 1. Create an empty workbook
            Workbook workbook = new Workbook();

            // 2. Save it as a macro‑enabled workbook to force creation of a VBA project
            workbook.Save(tempPath, SaveFormat.Xlsm);

            // 3. Reload the workbook so that the VBA project is available
            Workbook macroWorkbook = new Workbook(tempPath);

            // 4. Access the VBA project
            VbaProject vbaProject = macroWorkbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("Failed to obtain VBA project.");
                return;
            }

            // 5. Add a registered reference (example: stdole)
            // The libid string is the standard identifier for the stdole type library.
            string referenceName = "stdole";
            string libId = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#OLE Automation";

            int addedIndex = vbaProject.References.AddRegisteredReference(referenceName, libId);
            Console.WriteLine($"Registered reference added at index {addedIndex}.");

            // 6. Save the workbook with the new reference
            macroWorkbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook saved with VBA reference at: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
        finally
        {
            // Clean up the temporary file
            if (File.Exists(tempPath))
            {
                try { File.Delete(tempPath); } catch { /* ignore */ }
            }
        }
    }
}
