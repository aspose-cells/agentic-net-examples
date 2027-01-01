// Title: How to unprotect an Excel workbook's structure with a password and verify sheet edits using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# unprotect workbook structure with password example | verify worksheet addition after removing workbook protection with Aspose.Cells | remove Excel workbook structure protection and enable cell editing in .NET | load protected .xlsx, unprotect, add sheet, modify cell using Aspose.Cells C# | Aspose.Cells workbook.Unprotect password usage and validation
// Tags: unprotect workbook structure Aspose.Cells C# | password protected Excel workbook removal Aspose.Cells | add worksheet after unprotecting workbook Aspose.Cells | modify cell in unprotected workbook Aspose.Cells | save unprotected Excel file Aspose.Cells

using System;
using Aspose.Cells;

namespace UnprotectWorkbookDemo
{
    // The sample loads a password‑protected .xlsx file, calls Workbook.Unprotect with the correct password to lift workbook structure protection, then adds a new worksheet and updates a cell to confirm that editing is allowed, and finally saves the unprotected workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input (protected) and output (unprotected) workbooks
            const string inputPath = "protected_workbook.xlsx";
            const string outputPath = "unprotected_workbook.xlsx";

            // The password that protects the workbook structure
            const string workbookPassword = "myPassword";

            try
            {
                // Load the protected workbook
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // Unprotect the workbook structure using the correct password
                Console.WriteLine("Attempting to unprotect the workbook structure...");
                workbook.Unprotect(workbookPassword);
                Console.WriteLine("Workbook structure unprotected successfully.");

                // -----------------------------------------------------------------
                // Verify that sheet modifications are now allowed
                // -----------------------------------------------------------------

                // 1. Try to add a new worksheet
                try
                {
                    workbook.Worksheets.Add("NewSheet");
                    Console.WriteLine("Verification: Added a new worksheet successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Verification failed: Could not add a new worksheet. {ex.Message}");
                }

                // 2. Try to modify a cell in the first worksheet
                try
                {
                    Worksheet firstSheet = workbook.Worksheets[0];
                    firstSheet.Cells["A1"].PutValue("Modified after unprotect");
                    Console.WriteLine("Verification: Modified cell A1 in the first worksheet successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Verification failed: Could not modify a cell. {ex.Message}");
                }

                // Save the unprotected (and modified) workbook
                Console.WriteLine($"Saving the unprotected workbook to \"{outputPath}\"...");
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved successfully.");

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }

            Console.WriteLine("Press any key to exit.");
            Console.ReadKey();
        }
    }
}
