// Title: How to protect a workbook's structure with a password in Aspose.Cells for .NET and verify that worksheet deletion is blocked
// Common Searches: Aspose.Cells C# protect workbook structure with password and prevent sheet deletion | C# code to remove a worksheet after unprotecting a password‑protected workbook using Aspose.Cells | catch exception when trying to delete a sheet from a structure‑protected workbook in Aspose.Cells | save a workbook with structure protection then unprotect and delete a sheet in Aspose.Cells .NET | example of workbook structure protection and unprotection with Aspose.Cells for .NET
// Tags: protect workbook structure Aspose.Cells C# | prevent worksheet deletion password protection | unprotect workbook Aspose.Cells .NET | remove worksheet after unprotecting Aspose.Cells | structure protection exception handling Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookStructureProtectionDemo
{
    // The sample creates a new Workbook, adds a second worksheet, and applies structure protection with a password using Aspose.Cells for .NET. It saves the protected file, then attempts to delete the first worksheet, which throws an exception because the protection blocks the operation. After catching the exception, the workbook is unprotected with the same password, the worksheet is successfully removed, and the final workbook is saved.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the intermediate and final files
            const string protectedFile = "ProtectedWorkbook.xlsx";
            const string finalFile = "FinalWorkbook.xlsx";
            const string password = "SecretPwd123";

            // 1. Create a new workbook and add a couple of worksheets
            Workbook workbook = new Workbook();
            // The default workbook already contains one worksheet (index 0)
            // Add a second worksheet for testing deletion
            workbook.Worksheets.Add("SecondSheet");

            Console.WriteLine("Initial worksheets:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"- {ws.Name}");
            }

            // 2. Protect the workbook structure with a password
            // ProtectionType.Structure prevents adding, deleting, renaming, moving worksheets
            workbook.Protect(ProtectionType.Structure, password);
            workbook.Save(protectedFile, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook structure protected and saved to '{protectedFile}'.");

            // 3. Attempt to delete a worksheet while protection is active
            try
            {
                Console.WriteLine("\nAttempting to delete the first worksheet while protection is active...");
                workbook.Worksheets.RemoveAt(0); // This should throw an exception
                Console.WriteLine("Worksheet deleted (unexpected).");
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws a generic exception when operation is not allowed
                Console.WriteLine($"Deletion blocked as expected. Exception message: {ex.Message}");
            }

            // 4. Unprotect the workbook using the correct password
            try
            {
                workbook.Unprotect(password);
                Console.WriteLine("\nWorkbook unprotected successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nFailed to unprotect workbook. Exception: {ex.Message}");
                // If unprotect fails, we cannot continue safely
                workbook.Dispose();
                return;
            }

            // 5. Delete the worksheet now that protection is removed
            try
            {
                Console.WriteLine("\nAttempting to delete the first worksheet after unprotecting...");
                workbook.Worksheets.RemoveAt(0);
                Console.WriteLine("Worksheet deleted successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected failure when deleting worksheet: {ex.Message}");
            }

            // 6. Save the final workbook state
            workbook.Save(finalFile, SaveFormat.Xlsx);
            Console.WriteLine($"\nFinal workbook saved to '{finalFile}'. Remaining worksheets:");
            foreach (Worksheet ws in workbook.Worksheets)
            {
                Console.WriteLine($"- {ws.Name}");
            }

            // Clean up
            workbook.Dispose();
        }
    }
}
