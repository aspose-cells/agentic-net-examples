// Title: Add a COM type library reference to a VBA project in an XLSM workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add stdole COM library to VBA project in XLSM file | Aspose.Cells VbaProject References.AddRegisteredReference sample code | Insert OLE Automation library into a macro-enabled workbook with Aspose.Cells | Programmatically add a COM library to a VBA module using Aspose.Cells .NET | Create VBA module that uses stdole via Aspose.Cells in C#
// Tags: Aspose.Cells VBA COM library integration | VbaProject References.AddRegisteredReference usage | C# macro-enabled workbook COM library | stdole type library addition via Aspose.Cells | programmatic VBA module creation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaReferenceDemo
{
    // The example creates a macro-enabled XLSM workbook, loads its VBA project, adds a registered COM type library reference (stdole/OLE Automation) using VbaProject.References.AddRegisteredReference, inserts a simple VBA module that utilizes the reference, and saves the workbook to the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX, which does not contain a VBA project)
                Workbook workbook = new Workbook();

                // Save as a macro‑enabled workbook to create an empty VBA project
                string tempPath = Path.Combine(Path.GetTempPath(), "TempVbaWorkbook.xlsm");
                workbook.Save(tempPath, SaveFormat.Xlsm);

                // Reload the workbook so that the VBA project is fully initialized
                workbook = new Workbook(tempPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project.");
                    return;
                }

                // Define the COM library reference.
                // Example: reference to the OLE Automation library (stdole2.tlb) that ships with Windows.
                string comLibName = "stdole";
                string systemFolder = Environment.GetFolderPath(Environment.SpecialFolder.System);
                string tlbPath = Path.Combine(systemFolder, "stdole2.tlb");

                if (!File.Exists(tlbPath))
                {
                    Console.WriteLine($"COM type library not found at expected location: {tlbPath}");
                    return;
                }

                // Build the LIBID string in the format required by Aspose.Cells.
                // The GUID for stdole is {00020430-0000-0000-C000-000000000046}
                // Version 2.0, major version 0, and the path to the .tlb file.
                string libId = $"*\\G{{00020430-0000-0000-C000-000000000046}}#2.0#0#{tlbPath}#OLE Automation";

                // Add the registered reference to the VBA project.
                int referenceIndex = vbaProject.References.AddRegisteredReference(comLibName, libId);
                Console.WriteLine($"Successfully added COM reference '{comLibName}' at index {referenceIndex}.");

                // Optionally, add a simple VBA module that uses the reference.
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule demoModule = vbaProject.Modules[moduleIndex];
                demoModule.Codes =
                    "Sub ShowStdOleInfo()\r\n" +
                    "    Dim obj As stdole.StdPicture\r\n" +
                    "    MsgBox \"StdOle reference is available.\"\r\n" +
                    "End Sub";

                // Save the final workbook
                string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaWithComReference.xlsm");
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while adding the COM reference:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
