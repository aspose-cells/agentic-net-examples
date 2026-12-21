// Title: C# example: add a worksheet to a password‑protected workbook and handle an incorrect unprotect password with Aspose.Cells
// Common Searches: how to add a new sheet to a workbook that is password protected using Aspose.Cells in C# | Aspose.Cells C# example of unprotecting a workbook with an incorrect password | checking workbook protection status after a failed unprotect attempt with Aspose.Cells | saving a protected workbook as XLSX after successful unprotect in Aspose.Cells | protecting workbook structure and windows then inserting a worksheet with Aspose.Cells
// Tags: insert new sheet into protected workbook Aspose.Cells | protect workbook structure and windows Aspose.Cells C# | unprotect workbook with wrong password Aspose.Cells | handle unprotect exception Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsProtectedWorkbookDemo
{
    // The sample creates an XLSX workbook, protects its structure and windows with a password, adds a new worksheet named "AddedSheet", attempts to unprotect the workbook using an incorrect password and catches the resulting exception, verifies the workbook remains protected, then successfully unprotects it with the correct password and saves the file as "ProtectedWorkbookDemo.xlsx".
    class Program
    {
        static void Main(string[] args)
        {
            // Define passwords
            const string correctPassword = "Secret123";
            const string wrongPassword = "WrongPass";

            // Create a new workbook (default format is Xlsx)
            Workbook workbook = new Workbook();

            // Protect the entire workbook with a password
            // ProtectionType.All protects structure and windows
            workbook.Protect(ProtectionType.All, correctPassword);
            Console.WriteLine($"Workbook protected with password: {correctPassword}");

            // Verify protection status
            Console.WriteLine($"Is workbook protected? {workbook.IsWorkbookProtectedWithPassword}");

            // Add a new worksheet to the protected workbook
            int newSheetIndex = workbook.Worksheets.Add();
            Worksheet newSheet = workbook.Worksheets[newSheetIndex];
            newSheet.Name = "AddedSheet";
            Console.WriteLine($"Added new worksheet at index {newSheetIndex} with name '{newSheet.Name}'.");

            // Attempt to unprotect the workbook using an incorrect password
            try
            {
                workbook.Unprotect(wrongPassword);
                Console.WriteLine("Unexpected success: workbook unprotected with wrong password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Expected failure when unprotecting with wrong password: {ex.Message}");
            }

            // Check that the workbook is still protected
            Console.WriteLine($"Is workbook still protected after wrong attempt? {workbook.IsWorkbookProtectedWithPassword}");

            // Now unprotect with the correct password to demonstrate successful unprotection
            try
            {
                workbook.Unprotect(correctPassword);
                Console.WriteLine("Workbook successfully unprotected with correct password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error unprotecting with correct password: {ex.Message}");
            }

            // Verify final protection state
            Console.WriteLine($"Final protection state: {workbook.IsWorkbookProtectedWithPassword}");

            // Save the workbook to disk
            string outputPath = "ProtectedWorkbookDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
