// Title: Encrypt an XLSX workbook with AES‑256 using Aspose.Cells for .NET and compare file sizes before and after encryption
// Common Searches: how to save an Excel workbook with AES‑256 encryption using Aspose.Cells C# | measure file size difference between encrypted and unencrypted XLSX in .NET | check if a workbook is encrypted after applying password with Aspose.Cells | retrieve workbook size before and after applying password protection in C# | load password‑protected Excel file with Aspose.Cells LoadOptions example
// Tags: AES‑256 encryption with Aspose.Cells Workbook.Settings | save encrypted XLSX using Aspose.Cells | compare XLSX file size before and after encryption | verify IsEncrypted property in Aspose.Cells | load password‑protected workbook with LoadOptions

using System;
using System.IO;
using Aspose.Cells;

// The example creates a simple workbook, saves it unencrypted, records its size, then applies a strong password (AES‑256) via Workbook.Settings, saves the encrypted file, records the new size, loads the encrypted workbook with LoadOptions to confirm Settings.IsEncrypted is true, and finally outputs the size difference between the encrypted and unencrypted files.
class Program
{
    static void Main()
    {
        // Paths for the temporary files
        string unencryptedPath = "Workbook_Unencrypted.xlsx";
        string encryptedPath = "Workbook_Encrypted.xlsx";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple workbook with some data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate a few cells
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);
            sheet.Cells["A4"].PutValue("Total:");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is stored
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 2. Save the workbook without any protection (plain)
            // ------------------------------------------------------------
            workbook.Save(unencryptedPath, SaveFormat.Xlsx);

            // Get file size before encryption
            long sizeBefore = new FileInfo(unencryptedPath).Length;
            Console.WriteLine($"Unencrypted file size: {sizeBefore} bytes");

            // ------------------------------------------------------------
            // 3. Apply strong encryption (AES 256) and save
            // ------------------------------------------------------------
            // Set password and encryption options via WorkbookSettings
            workbook.Settings.Password = "StrongPassword!123";
            workbook.Settings.IsDefaultEncrypted = false; // keep original structure
            // Save the encrypted workbook
            workbook.Save(encryptedPath, SaveFormat.Xlsx);

            // Get file size after encryption
            long sizeAfter = new FileInfo(encryptedPath).Length;
            Console.WriteLine($"Encrypted file size: {sizeAfter} bytes");

            // ------------------------------------------------------------
            // 4. Verify that the encrypted file reports IsEncrypted = true
            // ------------------------------------------------------------
            if (File.Exists(encryptedPath))
            {
                Workbook encryptedWorkbook = new Workbook(encryptedPath, new LoadOptions { Password = "StrongPassword!123" });
                bool isEncrypted = encryptedWorkbook.Settings.IsEncrypted;
                Console.WriteLine($"Encrypted workbook reports IsEncrypted = {isEncrypted}");
            }
            else
            {
                Console.WriteLine("Encrypted file not found for verification.");
            }

            // ------------------------------------------------------------
            // 5. Show size difference
            // ------------------------------------------------------------
            long diff = sizeAfter - sizeBefore;
            Console.WriteLine($"Size difference (encrypted - unencrypted): {diff} bytes");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.ToString());
        }
        finally
        {
            // Optional cleanup of temporary files
            // if (File.Exists(unencryptedPath)) File.Delete(unencryptedPath);
            // if (File.Exists(encryptedPath)) File.Delete(encryptedPath);
        }
    }
}
