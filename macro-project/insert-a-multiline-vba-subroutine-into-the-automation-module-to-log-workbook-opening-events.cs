// Title: Add a multi‑line Workbook_Open VBA macro to an Automation module and save as XLSM using Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically insert a Workbook_Open event macro into a macro‑enabled workbook with Aspose.Cells C# | C# create VBA procedural module and add multi‑line subroutine using Aspose.Cells | using Aspose.Cells .NET to log workbook open events to a text file via VBA | save a workbook with VBA macros as .xlsm on the desktop using Aspose.Cells | Aspose.Cells insert VBA code that writes to the TEMP folder when the workbook opens
// Tags: Aspose.Cells VBA procedural module creation | C# add multi-line VBA subroutine | macro-enabled XLSM file generation Aspose | automated workbook open logging VBA | Aspose.Cells insert VBA code .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaInsert
{
    // Creates a new workbook, adds a procedural VBA module named 'Automation', inserts a multi‑line Workbook_Open subroutine that logs the opening timestamp to a text file in the TEMP directory, and saves the workbook as a macro‑enabled XLSM file on the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty)
                Workbook workbook = new Workbook();

                // Add a procedural VBA module named "Automation"
                int moduleIndex = workbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "Automation");
                VbaModule automationModule = workbook.VbaProject.Modules[moduleIndex];

                // Multi‑line VBA subroutine that logs workbook opening events
                automationModule.Codes =
                    "Sub Workbook_Open()\r\n" +
                    "    Dim logPath As String\r\n" +
                    "    logPath = Environ(\"TEMP\") & \"\\WorkbookOpenLog.txt\"\r\n" +
                    "    Dim fso As Object\r\n" +
                    "    Set fso = CreateObject(\"Scripting.FileSystemObject\")\r\n" +
                    "    Dim ts As Object\r\n" +
                    "    Set ts = fso.OpenTextFile(logPath, 8, True)\r\n" +
                    "    ts.WriteLine \"Workbook opened at \" & Now\r\n" +
                    "    ts.Close\r\n" +
                    "End Sub";

                // Determine output path (Desktop for easy access)
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = Path.Combine(desktop, "WorkbookWithAutomation.xlsm");

                // Save as macro‑enabled workbook
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("The VBA module 'Automation' contains the Workbook_Open subroutine.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
