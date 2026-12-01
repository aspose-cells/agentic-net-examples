// Title: How to add a Microsoft XML 6.0 (MSXML6) reference to a VBA project in a macro‑enabled .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to insert MSXML6 type library reference into a VBA project with Aspose.Cells | Aspose.Cells VbaProject add registered reference for Microsoft XML 6.0 in .xlsm file | Create macro‑enabled workbook and attach MSXML6 library using Aspose.Cells for .NET | How to programmatically add a VBA reference to msxml6.dll with Aspose.Cells | Add VBA module and MSXML6 reference to Excel workbook via Aspose.Cells C# example
// Tags: Aspose.Cells add VBA reference MSXML6 | C# add registered VBA reference to .xlsm workbook | Aspose.Cells VbaProject add type library reference | macro-enabled workbook VBA module creation Aspose.Cells | programmatic MSXML6 library reference Excel VBA C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaReferenceDemo
{
    // The C# program creates a macro‑enabled workbook, ensures a VBA project exists, adds a simple VBA class module, registers the Microsoft XML 6.0 (MSXML6) type library using its libid, and saves the .xlsm file to the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the output workbook will be saved
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaWithMsXmlReference.xlsm");

            try
            {
                // 1. Create a new workbook (by default it is a macro‑enabled workbook in memory)
                Workbook workbook = new Workbook();

                // 2. Ensure the workbook has a VBA project.
                // Aspose.Cells creates a VbaProject automatically for macro‑enabled formats.
                // To guarantee the project exists, we save and reload as .xlsm if necessary.
                if (workbook.VbaProject == null)
                {
                    // Save a temporary macro‑enabled file and reload it to get a VbaProject instance.
                    string tempPath = Path.GetTempFileName().Replace(".tmp", ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // 3. Add a simple VBA module (optional, just to demonstrate that the project works)
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
                VbaModule demoModule = workbook.VbaProject.Modules[moduleIndex];
                demoModule.Codes = @"
Public Sub ShowMessage()
    MsgBox ""VBA project with MSXML6 reference is ready.""
End Sub";

                // 4. Add a reference to Microsoft XML, v6.0 (MSXML6) library.
                // The libid string is the type library identifier for MSXML6.
                // This value works on typical Windows installations (adjust if your system differs).
                string referenceName = "MSXML6";
                string libId = "*\\G{88d969c5-f192-11d4-a65f-0040963251e5}#6.0#0#C:\\Windows\\System32\\msxml6.dll#MSXML 6.0";

                // Add the registered reference to the VBA project.
                int refIndex = workbook.VbaProject.References.AddRegisteredReference(referenceName, libId);
                Console.WriteLine($"Added reference '{referenceName}' at index {refIndex}.");

                // 5. Save the workbook as a macro‑enabled file.
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while creating the workbook or adding the reference:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
