// Title: How to add an external COM type library reference to a VBA project in a macro‑enabled XLSM workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add stdole COM reference to VBA project in XLSM workbook | register external COM library in VBA project with Aspose.Cells .NET | add VBA module and COM reference to macro‑enabled workbook using Aspose.Cells | combine two workbooks after inserting VBA code with Aspose.Cells C# | example of VbaProject.References.AddRegisteredReference in Aspose.Cells
// Tags: register stdole library Aspose.Cells VbaProject | insert VBA class module into XLSM workbook C# | merge secondary workbook into macro-enabled file Aspose.Cells | save macro-enabled workbook with VBA code Aspose.Cells | VbaProject.References.AddRegisteredReference example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsComInteropDemo
{
    // The example creates a macro‑enabled XLSM workbook, adds a VBA class module with sample code, registers the stdole COM type library via VbaProject.References.AddRegisteredReference, merges a second workbook using the Combine API, saves the result, and outputs module and reference details to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new macro‑enabled workbook
                Workbook workbook = new Workbook(FileFormatType.Xlsm);

                // Access the VBA project (created automatically for Xlsm workbooks)
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VbaProject. Ensure the workbook is saved as a macro‑enabled format.");
                    return;
                }

                // Add a new VBA module (using Class type which is always available)
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule vbaModule = vbaProject.Modules[moduleIndex];

                // Set VBA code in the module
                vbaModule.Codes = @"
Sub ShowMessage()
    MsgBox ""Hello from Aspose.Cells VBA module!""
End Sub
";

                // Add a reference to an external COM type library (stdole)
                string stdOleLibId = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#OLE Automation";
                int refId = vbaProject.References.AddRegisteredReference("stdole", stdOleLibId);
                Console.WriteLine($"Added COM reference 'stdole' with ID {refId}.");

                // Create a second workbook to demonstrate the Combine API
                Workbook secondWorkbook = new Workbook();
                secondWorkbook.Worksheets[0].Cells["A1"].PutValue("Data from second workbook");
                workbook.Combine(secondWorkbook);
                Console.WriteLine("Combined second workbook into the main workbook.");

                // Save the workbook to a temporary location
                string outputPath = Path.Combine(Path.GetTempPath(), "AsposeCellsComInteropDemo.xlsm");
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");

                // Verify VBA module and COM reference details
                Console.WriteLine($"Module Name: {vbaModule.Name}");
                Console.WriteLine($"Module Type: {vbaModule.Type}");
                Console.WriteLine($"Module Code Length: {vbaModule.Codes?.Length ?? 0} characters");
                Console.WriteLine($"Total VBA References: {vbaProject.References.Count}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
