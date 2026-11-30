// Title: Insert a Workbook_Open VBA macro into an Automation module of a macro‑enabled XLSM workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically add a Workbook_Open event macro to an XLSM file with Aspose.Cells C# | using Aspose.Cells to create a VBA Automation module and insert multi‑line VBA code | save a new workbook as macro‑enabled and ensure a VBA project exists with Aspose.Cells | add a VBA subroutine that logs opening time to cell A1 via Aspose.Cells .NET | C# code to embed a Workbook_Open VBA routine into an existing Excel macro project
// Tags: Aspose.Cells add VBA Automation module | Aspose.Cells insert Workbook_Open macro | create macro-enabled XLSM workbook C# | write timestamp to cell via VBA Aspose.Cells | force VBA project creation temporary save Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaInsert
{
    // The example creates a new workbook, forces a VBA project by temporarily saving it as XLSM, adds a procedural Automation module named "Automation", injects a multi‑line Workbook_Open subroutine that writes the current timestamp to cell A1 and shows a message box, ensures at least one worksheet exists, and saves the macro‑enabled workbook to the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "WorkbookWithAutomationModule.xlsm");

            // Create a new workbook (initially without VBA project)
            Workbook workbook = new Workbook();

            // Aspose.Cells creates a VBA project only when the workbook is saved as a macro‑enabled format.
            // Save a temporary macro‑enabled file, reload it, then delete the temporary file.
            string tempPath = Path.GetTempFileName().Replace(".tmp", ".xlsm");
            workbook.Save(tempPath, SaveFormat.Xlsm);
            workbook = new Workbook(tempPath);
            File.Delete(tempPath);

            // Access the VBA project (it now exists)
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("Failed to create VBA project.");
                return;
            }

            // ------------------------------------------------------------
            // 1. Add an Automation module (Procedural type) named "Automation"
            // ------------------------------------------------------------
            int automationModuleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "Automation");
            VbaModule automationModule = vbaProject.Modules[automationModuleIndex];

            // Multi‑line VBA subroutine that logs the workbook opening event.
            // The code writes a timestamp into cell A1 of the first worksheet and shows a message box.
            string vbaCode = 
                "Sub Workbook_Open()\r\n" +
                "    Dim ws As Worksheet\r\n" +
                "    Set ws = ThisWorkbook.Sheets(1)\r\n" +
                "    ws.Cells(1, 1).Value = \"Opened at: \" & Now\r\n" +
                "    MsgBox \"Workbook has been opened.\"\r\n" +
                "End Sub";

            automationModule.Codes = vbaCode;

            // ------------------------------------------------------------
            // 2. (Optional) Ensure there is at least one worksheet to receive the log.
            // ------------------------------------------------------------
            if (workbook.Worksheets.Count == 0)
            {
                workbook.Worksheets.Add();
            }

            // Save the workbook with the new VBA module
            workbook.Save(outputPath, SaveFormat.Xlsm);

            Console.WriteLine($"Workbook saved with Automation module at: {outputPath}");
        }
    }
}
