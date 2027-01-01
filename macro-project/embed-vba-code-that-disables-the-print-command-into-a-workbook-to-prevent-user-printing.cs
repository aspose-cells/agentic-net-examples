// Title: How to embed a VBA macro that disables printing into an Excel .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add Workbook_BeforePrint event to prevent users from printing an .xlsm file | embed VBA code in a macro-enabled workbook with Aspose.Cells to cancel the print operation | create Excel workbook with disabled print command using Aspose.Cells VbaProject in C# | save macro-enabled Excel file that shows a message when printing is attempted via Aspose.Cells | programmatically add a ThisWorkbook module containing print‑disable VBA using Aspose.Cells .NET
// Tags: Aspose.Cells embed VBA macro print cancellation | C# Workbook_BeforePrint event Aspose.Cells | create macro-enabled .xlsm with disabled printing | Aspose.Cells VbaProject module creation for print control | programmatic generation of .xlsm with print restriction using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaPrintDisable
{
    // The C# example creates a new workbook, accesses its VbaProject, adds a ThisWorkbook module, injects a Workbook_BeforePrint VBA procedure that cancels printing and displays a message, and saves the result as a macro‑enabled .xlsm file on the desktop.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Access the VBA project of the workbook
                VbaProject vbaProject = workbook.VbaProject;

                // Add a Document module (ThisWorkbook) to handle workbook events
                int docModuleIndex = vbaProject.Modules.Add(VbaModuleType.Document, "ThisWorkbook");
                VbaModule docModule = vbaProject.Modules[docModuleIndex];

                // VBA code that cancels any print operation
                string vbaCode = 
                    "Private Sub Workbook_BeforePrint(Cancel As Boolean)\r\n" +
                    "    Cancel = True\r\n" +
                    "    MsgBox \"Printing has been disabled by the workbook policy.\"\r\n" +
                    "End Sub";

                // Assign the code to the module
                docModule.Codes = vbaCode;

                // Define output path (saved on the desktop for easy access)
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outputPath = System.IO.Path.Combine(desktop, "PrintDisabledWorkbook.xlsm");

                // Save the workbook as a macro‑enabled file
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                Console.WriteLine("The embedded VBA code will prevent users from printing the workbook.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
