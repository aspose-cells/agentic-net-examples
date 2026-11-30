// Title: Add the Microsoft Outlook Object Library reference to a VBA project in an Excel .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically add an Outlook reference to a VBA project with Aspose.Cells in C# | C# code to embed Outlook email sending VBA module into an .xlsm file using Aspose.Cells | Aspose.Cells VbaProject add registered reference example for Outlook automation | create macro-enabled workbook and add Outlook Object Library reference via C# | using Aspose.Cells to insert VBA code that sends email through Outlook
// Tags: aspose.cells add outlook reference to vba project | c# create macro-enabled xlsm workbook with aspose.cells | vba project add registered reference outlook library | embed outlook sendmail VBA module using aspose.cells | aspose.cells vba module insertion for email automation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsOutlookReferenceDemo
{
    // The example creates a macro‑enabled .xlsm workbook, accesses its VbaProject, adds a registered reference to the Microsoft Outlook Object Library, inserts a VBA module that sends an email via Outlook, and saves the workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook on the desktop
            string outputPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                "WorkbookWithOutlookReference.xlsm");

            try
            {
                // 1. Create a new workbook (initially without a VBA project)
                Workbook workbook = new Workbook();

                // 2. Save as a macro‑enabled workbook to force creation of a VBA project
                workbook.Save(outputPath, SaveFormat.Xlsm);

                // 3. Reload the workbook only if the file was created successfully
                if (!File.Exists(outputPath))
                {
                    Console.WriteLine($"Failed to create workbook at: {outputPath}");
                    return;
                }

                workbook = new Workbook(outputPath);

                // 4. Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to obtain VBA project.");
                    return;
                }

                // 5. Add a reference to the Microsoft Outlook Object Library
                // The libid string corresponds to Outlook 16.0 (Office 2016/365). Adjust if needed.
                string outlookLibId = "*\\G{00062FFF-0000-0000-C000-000000000046}#9.0#0#C:\\Program Files\\Microsoft Office\\Office16\\MSOUTL.OLB#Microsoft Outlook 16.0 Object Library";
                int refIndex = vbaProject.References.AddRegisteredReference("Outlook", outlookLibId);
                Console.WriteLine($"Outlook reference added at index {refIndex}.");

                // 6. Add a simple VBA module that uses Outlook to send an email
                // Use VbaModuleType.Class (standard module) as the correct enum value
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "OutlookAutomation");
                VbaModule outlookModule = vbaProject.Modules[moduleIndex];
                outlookModule.Codes = @"
Sub SendTestMail()
    Dim outlookApp As Object
    Dim mailItem As Object

    Set outlookApp = CreateObject(""Outlook.Application"")
    Set mailItem = outlookApp.CreateItem(0) ' 0 = olMailItem

    With mailItem
        .To = ""recipient@example.com""
        .Subject = ""Test Email from VBA""
        .Body = ""This email was sent by VBA code embedded in an Excel workbook.""
        .Send
    End With

    Set mailItem = Nothing
    Set outlookApp = Nothing
End Sub
";

                // 7. Save the workbook with the new VBA project and reference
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
