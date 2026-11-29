// Title: Encrypt an Excel workbook with AES‑256 using Aspose.Cells for .NET and verify the encrypted file size increase
// Common Searches: how to encrypt an .xlsx file with AES-256 using Aspose.Cells in C# | Aspose.Cells .NET set workbook password and check encrypted file size | compare original and encrypted Excel file sizes after applying password protection with Aspose.Cells | C# example for saving workbook with OoxmlSaveOptions and AES-256 encryption | verify that Aspose.Cells AES-256 encrypted workbook size is larger than the original
// Tags: AES-256 encryption Aspose.Cells .NET | Workbook.Settings.Password encryption | OoxmlSaveOptions encrypted .xlsx | file size comparison after Excel encryption | C# Aspose.Cells workbook protection

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

// The sample creates a workbook, adds data and a formula, saves it unencrypted, then enables AES‑256 encryption by assigning a password to Workbook.Settings.Password and saving with OoxmlSaveOptions. It reads the file sizes of the original and encrypted files and confirms that the encrypted workbook is larger, demonstrating successful encryption and size verification.
class Program
{
    static void Main()
    {
        try
        {
            // Paths for the output files
            const string originalPath = "OriginalWorkbook.xlsx";
            const string encryptedPath = "EncryptedWorkbook.xlsx";

            // Create a new workbook and add some sample data
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];
            var cells = sheet.Cells;

            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.25);
            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(0.95);
            cells["A4"].PutValue("Total");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas to ensure the total is computed
            workbook.CalculateFormula();

            // Save the workbook without encryption
            workbook.Save(originalPath, SaveFormat.Xlsx);
            long originalSize = new FileInfo(originalPath).Length;
            Console.WriteLine($"Original file saved: {originalPath} ({originalSize} bytes)");

            // Apply AES‑256 encryption by setting the workbook password
            workbook.Settings.Password = "StrongPassword!123";

            // Save the workbook with encryption
            // OoxmlSaveOptions can be used for additional options if needed
            var encryptOptions = new OoxmlSaveOptions(SaveFormat.Xlsx);
            workbook.Save(encryptedPath, encryptOptions);
            long encryptedSize = new FileInfo(encryptedPath).Length;
            Console.WriteLine($"Encrypted file saved: {encryptedPath} ({encryptedSize} bytes)");

            // Verify that the encrypted file size is larger than the original
            if (encryptedSize > originalSize)
            {
                Console.WriteLine("Verification passed: Encrypted file size is larger than the original file size.");
            }
            else
            {
                Console.WriteLine("Verification failed: Encrypted file size is not larger than the original file size.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
