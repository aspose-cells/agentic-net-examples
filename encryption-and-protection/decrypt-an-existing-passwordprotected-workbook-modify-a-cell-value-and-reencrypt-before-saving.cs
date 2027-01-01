// Title: Open a password‑protected XLSX workbook, edit a cell, and re‑encrypt it with Aspose.Cells for .NET
// Common Searches: C# load encrypted Excel file with password using Aspose.Cells LoadOptions | Aspose.Cells change cell value in a password‑protected workbook | Re‑encrypt an XLSX file with a new password after editing using Aspose.Cells | Verify that a saved Excel workbook is encrypted in C# Aspose.Cells | Update cell A1 in a protected Excel sheet and save with a different password Aspose.Cells
// Tags: load encrypted XLSX with Aspose.Cells LoadOptions | modify cell value Aspose.Cells worksheet | set workbook password Aspose.Cells Settings | save re‑encrypted Excel file Aspose.Cells | verify encrypted workbook load Aspose.Cells

using System;
using Aspose.Cells;

// Demonstrates how to open an encrypted XLSX workbook by providing the opening password via LoadOptions, change the value of cell A1 on the first worksheet, assign a new password through workbook.Settings.Password to re‑encrypt the file, save the modified workbook, and confirm the encryption by re‑loading it with the new password.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input (encrypted) and output workbooks.
        // Adjust these paths as needed for your environment.
        string inputFilePath = "protected_workbook.xlsx";
        string outputFilePath = "modified_and_reencrypted.xlsx";

        // Password used to open the existing encrypted workbook.
        // Change this to the actual password of your file.
        string openPassword = "openPassword123";

        // Password to be applied when re‑encrypting the workbook.
        // It can be the same as the original password or a new one.
        string savePassword = "savePassword456";

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the password‑protected workbook.
            // -----------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = openPassword
            };

            Workbook workbook = new Workbook(inputFilePath, loadOptions);
            Console.WriteLine($"Workbook loaded. IsEncrypted: {workbook.Settings.IsEncrypted}");

            // -----------------------------------------------------------------
            // 2. Modify a cell value.
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            // Example: change cell A1 to a new string.
            sheet.Cells["A1"].PutValue("Modified value");
            Console.WriteLine("Cell A1 updated.");

            // -----------------------------------------------------------------
            // 3. Apply (or re‑apply) encryption password before saving.
            // -----------------------------------------------------------------
            workbook.Settings.Password = savePassword; // This encrypts the file on Save.
            Console.WriteLine($"Encryption password set. IsEncrypted will be true after save.");

            // -----------------------------------------------------------------
            // 4. Save the workbook.
            // -----------------------------------------------------------------
            workbook.Save(outputFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputFilePath}'.");

            // Verify that the saved file is encrypted.
            Workbook verifyWorkbook = new Workbook(outputFilePath, new LoadOptions { Password = savePassword });
            Console.WriteLine($"Verification load successful. IsEncrypted: {verifyWorkbook.Settings.IsEncrypted}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
