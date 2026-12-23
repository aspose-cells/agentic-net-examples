// Title: Add an opening password to an Excel workbook and then remove it with Aspose.Cells for .NET (C#)
// Common Searches: C# code to set an opening password on an .xlsx file using Aspose.Cells | how to open a password‑protected Excel workbook with Aspose.Cells and save it without a password | remove workbook opening password programmatically with Aspose.Cells .NET | Aspose.Cells example for encrypting and decrypting Excel files in C#
// Tags: Workbook.Settings.Password Aspose.Cells | LoadOptions.Password protected Excel Aspose.Cells | save workbook without opening password Aspose.Cells | C# Excel file encryption Aspose.Cells | remove workbook password Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPasswordDemo
{
    // The example creates a simple workbook, assigns an opening password via Workbook.Settings.Password, saves it, reloads the protected file using LoadOptions.Password, clears the password by setting Settings.Password to null, and finally saves the workbook again without any opening password, confirming the file can be opened freely.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file names (can be overridden by command‑line arguments)
            string originalFile = "SampleWorkbook.xlsx";
            string protectedFile = "SampleWorkbook_Protected.xlsx";
            string unprotectedFile = "SampleWorkbook_Unprotected.xlsx";
            string password = "Secret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple workbook (or load an existing one)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Add some demo data so the file is not empty
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                // Save the original workbook (optional, just for reference)
                workbook.Save(originalFile, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalFile}'.");

                // ------------------------------------------------------------
                // 2. Apply an opening password and save the workbook
                // ------------------------------------------------------------
                workbook.Settings.Password = password; // set opening password
                workbook.Save(protectedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook protected with opening password and saved to '{protectedFile}'.");

                // ------------------------------------------------------------
                // 3. Load the password‑protected workbook using the password
                // ------------------------------------------------------------
                if (!File.Exists(protectedFile))
                    throw new FileNotFoundException($"Protected file not found: {protectedFile}");

                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password // provide password for opening
                };

                Workbook protectedWorkbook = new Workbook(protectedFile, loadOptions);
                Console.WriteLine("Password‑protected workbook loaded successfully.");

                // ------------------------------------------------------------
                // 4. Remove the opening password
                // ------------------------------------------------------------
                // Clear the opening password by setting it to null or empty
                protectedWorkbook.Settings.Password = null;

                // Verify that the workbook is still loaded (structure protection not applied here)
                Console.WriteLine($"Is workbook protected with password? {protectedWorkbook.IsWorkbookProtectedWithPassword}");

                // ------------------------------------------------------------
                // 5. Save the workbook without an opening password
                // ------------------------------------------------------------
                protectedWorkbook.Save(unprotectedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without opening password to '{unprotectedFile}'.");

                // ------------------------------------------------------------
                // 6. Confirm that the new file can be opened without a password
                // ------------------------------------------------------------
                if (!File.Exists(unprotectedFile))
                    throw new FileNotFoundException($"Unprotected file not found: {unprotectedFile}");

                Workbook finalCheck = new Workbook(unprotectedFile);
                Console.WriteLine("Final workbook opened without a password successfully.");
                Console.WriteLine($"Number of worksheets: {finalCheck.Worksheets.Count}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
