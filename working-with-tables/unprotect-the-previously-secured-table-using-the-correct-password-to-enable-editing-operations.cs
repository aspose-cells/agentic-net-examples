// Title: How to unprotect a password‑protected worksheet in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# unprotect worksheet with password example | remove protection from an Excel sheet using Aspose.Cells .NET | C# code to unlock a protected .xlsx worksheet with Aspose.Cells | programmatically unprotect an Excel worksheet using Aspose.Cells workbook.Unprotect | edit cells after unprotecting a worksheet with Aspose.Cells in C#
// Tags: Aspose.Cells worksheet.Unprotect C# | remove worksheet protection Aspose.Cells .NET | unprotect password protected Excel sheet Aspose.Cells | edit cells after worksheet unprotect C# | protect and unprotect worksheet example Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UnprotectWorksheetDemo
{
    // The sample checks for a workbook named "ProtectedTable.xlsx", creates and protects it if missing, then loads the file, verifies the worksheet is protected, calls worksheet.Unprotect with the correct password, writes a timestamp to cell A1 to prove editability, and saves the result as "UnprotectedResult.xlsx" while handling any exceptions.
    class Program
    {
        // Path to the workbook that will be created/protected/unprotected
        private const string WorkbookPath = "ProtectedTable.xlsx";

        // Password used to protect the worksheet
        private const string ProtectionPassword = "Secret123";

        static void Main(string[] args)
        {
            try
            {
                // Step 1: Ensure a workbook exists. If it does not, create one and protect it.
                if (!File.Exists(WorkbookPath))
                {
                    CreateAndProtectWorkbook();
                    Console.WriteLine($"Workbook created and protected with password \"{ProtectionPassword}\".");
                }
                else
                {
                    Console.WriteLine("Workbook already exists. Skipping creation step.");
                }

                // Step 2: Load the workbook that contains the protected worksheet.
                Workbook workbook = new Workbook(WorkbookPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that the worksheet is indeed protected before attempting to unprotect.
                Console.WriteLine($"Worksheet \"{worksheet.Name}\" protected status before unprotect: {worksheet.IsProtected}");

                // Step 3: Unprotect the worksheet using the correct password.
                // The Unprotect method throws an exception if the password is incorrect.
                worksheet.Unprotect(ProtectionPassword);
                Console.WriteLine("Worksheet successfully unprotected.");

                // Verify that the worksheet is now unprotected.
                Console.WriteLine($"Worksheet protected status after unprotect: {worksheet.IsProtected}");

                // Step 4: Perform an editing operation to demonstrate that the sheet is editable.
                // For example, write a timestamp into cell A1.
                worksheet.Cells["A1"].PutValue($"Unprotected on {DateTime.Now:G}");
                Console.WriteLine("Edited cell A1 with a timestamp.");

                // Step 5: Save the workbook with the changes.
                string outputPath = "UnprotectedResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – do not hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateAndProtectWorkbook()
        {
            // Create a new workbook with a single worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SecureTable";

            // Add some sample data that will later be edited after unprotecting.
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(15);

            // Protect the worksheet with the specified password.
            // Using ProtectionType.All to lock all editable aspects.
            sheet.Protect(ProtectionType.All, ProtectionPassword, null);

            // Save the protected workbook.
            workbook.Save(WorkbookPath, SaveFormat.Xlsx);
        }
    }
}
