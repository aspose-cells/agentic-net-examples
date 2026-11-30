// Title: Encrypt an Excel workbook with 256‑bit Microsoft Strong Cryptographic Provider using Aspose.Cells for .NET
// Common Searches: how to encrypt an XLSX file with 256‑bit Microsoft Strong Cryptographic Provider in C# using Aspose.Cells | Aspose.Cells set workbook password and strong encryption for Excel in .NET | C# example for applying StrongCryptographicProvider encryption to a workbook with Aspose.Cells | save encrypted Excel workbook with 256‑bit key using Aspose.Cells API | using SetEncryptionOptions to protect Excel files with strong encryption in Aspose.Cells
// Tags: Aspose.Cells workbook encryption 256-bit | Microsoft Strong Cryptographic Provider Aspose.Cells | SetEncryptionOptions C# Excel encryption | Encrypt XLSX with Aspose.Cells | Workbook password protection Aspose.Cells .NET | StrongCryptographicProvider encryption option

using System;
using Aspose.Cells;

// The sample creates a workbook, fills it with data and a formula, calculates the formula, assigns a password, applies 256‑bit encryption via the Microsoft Strong Cryptographic Provider using Aspose.Cells' SetEncryptionOptions, and saves the encrypted file as EncryptedWorkbook.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and add some sample data
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "SampleData";
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Price");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(2.5);
            worksheet.Cells["A3"].PutValue("Orange");
            worksheet.Cells["B3"].PutValue(1.8);
            worksheet.Cells["A4"].PutValue("Total:");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas to ensure the total is computed
            workbook.CalculateFormula();

            // Set a strong password (the password itself is a string; the key length is defined separately)
            string password = "MyStrong256BitPassword!@#123";
            workbook.Settings.Password = password;

            // Apply strong encryption using Microsoft Strong Cryptographic Provider with a 256‑bit key
            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

            // Save the encrypted workbook
            string outputPath = "EncryptedWorkbook.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved with strong encryption to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
