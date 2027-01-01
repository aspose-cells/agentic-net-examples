// Title: Programmatically add the Microsoft Scripting Runtime COM reference to a VBA project in an XLSM workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to add Microsoft Scripting Runtime reference to VBA project with Aspose.Cells C# | Aspose.Cells C# add COM library reference to macro-enabled workbook | add scrrun.dll as a VBA reference using Aspose.Cells API | create VBA module that uses FileSystemObject via Aspose.Cells in C# | save XLSM file with COM reference using Aspose.Cells for .NET
// Tags: Aspose.Cells add COM reference to VBA project | VbaProjectReferenceCollection AddRegisteredReference example | macro-enabled XLSM workbook with Microsoft Scripting Runtime | C# insert VBA module using Aspose.Cells | programmatic VBA reference to scrrun.dll

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaReferenceDemo
{
    // The C# sample creates a macro‑enabled XLSM workbook, ensures a VBA project exists, adds a registered COM reference to the Microsoft Scripting Runtime (scrrun.dll) via VbaProjectReferenceCollection, inserts a simple VBA module that utilizes FileSystemObject, and saves the workbook to the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "WorkbookWithScriptingReference.xlsm");

            try
            {
                // 1. Create a new workbook (initially without a VBA project)
                Workbook workbook = new Workbook();

                // 2. Ensure the workbook has a VBA project.
                //    A VBA project is created only for macro-enabled formats.
                //    Save as .xlsm, reload, then delete the temporary file.
                string tempPath = Path.GetTempFileName().Replace(".tmp", ".xlsm");
                workbook.Save(tempPath, SaveFormat.Xlsm);
                workbook = new Workbook(tempPath);
                File.Delete(tempPath);

                // 3. Access the VBA project reference collection
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project.");
                    return;
                }

                VbaProjectReferenceCollection references = vbaProject.References;

                // 4. Define the COM library reference (Microsoft Scripting Runtime)
                //    The libid format: "*\\G{<GUID>}#<Version>#0#<FullPath>#<Description>"
                //    Adjust the path if your Windows installation uses a different folder.
                string referenceName = "Scripting";
                string libId = "*\\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\\Windows\\System32\\scrrun.dll#Microsoft Scripting Runtime";

                // 5. Add the registered reference to the VBA project
                int refIndex = references.AddRegisteredReference(referenceName, libId);
                Console.WriteLine($"Added COM reference '{referenceName}' at index {refIndex}.");

                // 6. Optionally, add a simple VBA module that uses the reference
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = @"
Sub TestFileSystemObject()
    Dim fso As New FileSystemObject
    Dim folderPath As String
    folderPath = Environ(""USERPROFILE"")
    MsgBox ""User profile folder: "" & folderPath
End Sub";

                // 7. Save the workbook with the added reference and module
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
