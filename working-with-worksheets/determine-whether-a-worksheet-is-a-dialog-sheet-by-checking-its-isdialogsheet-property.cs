using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetDialogCheck
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// The program determines whether each worksheet in a workbook is a dialog sheet.
        /// It checks the Worksheet.Type property against SheetType.Dialog.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to an existing Excel file.
        /// If omitted, the program creates a sample workbook with a regular sheet and a dialog sheet.
        /// </param>
        static void Main(string[] args)
        {
            Workbook workbook = null;
            string workbookPath = args.Length > 0 ? args[0] : string.Empty;

            if (!string.IsNullOrEmpty(workbookPath) && File.Exists(workbookPath))
            {
                try
                {
                    Console.WriteLine($"Loading workbook from \"{workbookPath}\"...");
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // No valid input file supplied – create a sample workbook.
                Console.WriteLine("No valid input file supplied. Creating a sample workbook...");

                try
                {
                    workbook = new Workbook(); // creates a workbook with one default worksheet.

                    // Rename the default worksheet for clarity.
                    Worksheet regularSheet = workbook.Worksheets[0];
                    regularSheet.Name = "RegularSheet";

                    // Add a dialog sheet (Worksheets.Add returns the index of the new sheet).
                    int dialogIndex = workbook.Worksheets.Add(SheetType.Dialog);
                    Worksheet dialogSheet = workbook.Worksheets[dialogIndex];
                    dialogSheet.Name = "DialogSheet";

                    // Populate a cell in each sheet so the file is not empty.
                    regularSheet.Cells["A1"].PutValue("This is a regular worksheet.");
                    dialogSheet.Cells["A1"].PutValue("This is a dialog worksheet.");

                    // Save the sample workbook so the user can inspect it later.
                    string samplePath = "SampleWorkbook.xlsx";
                    workbook.Save(samplePath);
                    Console.WriteLine($"Sample workbook saved as \"{samplePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create or save sample workbook: {ex.Message}");
                    return;
                }
            }

            // At this point 'workbook' is guaranteed to be non‑null.
            Console.WriteLine("\nWorksheet dialog sheet detection results:");
            Console.WriteLine("---------------------------------------------------");

            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The Worksheet.Type property returns a SheetType enum.
                    // SheetType.Dialog corresponds to a dialog sheet.
                    bool isDialogSheet = sheet.Type == SheetType.Dialog;

                    Console.WriteLine($"Name: \"{sheet.Name}\", Index: {sheet.Index}, IsDialogSheet: {isDialogSheet}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing worksheets: {ex.Message}");
            }

            Console.WriteLine("\nProcessing completed.");
        }
    }
}