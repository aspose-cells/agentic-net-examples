using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetSheetIdDiagnostic
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the path to an Excel file.
        /// If no argument is supplied, it attempts to load "sample.xlsx" from the executable directory.
        /// The program iterates over all worksheets in the workbook and prints each worksheet's name
        /// together with its internal SheetId (TabId) for diagnostic purposes.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Determine the workbook file to load
                string workbookPath;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                }
                else
                {
                    // Fallback to a default file in the same folder as the executable
                    string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                    workbookPath = Path.Combine(exeDir, "sample.xlsx");

                    if (!File.Exists(workbookPath))
                    {
                        Console.WriteLine("No workbook path supplied and default file 'sample.xlsx' not found.");
                        Console.WriteLine("Usage: WorksheetSheetIdDiagnostic.exe <path-to-workbook>");
                        return;
                    }
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");
                Console.WriteLine();

                // Iterate over each worksheet and report its SheetId (TabId)
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Worksheet.TabId is the internal identifier for the sheet (SheetId)
                    int sheetId = sheet.TabId;
                    string sheetName = sheet.Name;

                    Console.WriteLine($"Worksheet Name: \"{sheetName}\", SheetId (TabId): {sheetId}");
                }

                Console.WriteLine();
                Console.WriteLine("Diagnostic reporting completed successfully.");
            }
            catch (Exception ex)
            {
                // Capture any unexpected errors and display them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}