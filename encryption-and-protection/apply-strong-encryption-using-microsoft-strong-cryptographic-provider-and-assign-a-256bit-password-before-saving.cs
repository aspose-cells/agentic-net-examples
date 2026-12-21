// Title: Encrypt an Excel workbook with a 256‑bit password using Aspose.Cells and Microsoft Strong Cryptographic Provider (C#)
// Common Searches: how to encrypt an .xlsx file with a 256‑bit password using Aspose.Cells in C# | Aspose.Cells set workbook password and apply Microsoft Strong Cryptographic Provider encryption | C# example for applying strong cryptographic provider to an Excel workbook with Aspose.Cells | save encrypted Excel workbook with 256‑bit key using Aspose.Cells SetEncryptionOptions | protect Excel file with strong encryption using Aspose.Cells .NET library
// Tags: Aspose.Cells workbook strong encryption 256-bit | SetEncryptionOptions Microsoft Strong Cryptographic Provider | Encrypt Excel file with password Aspose.Cells C# | Workbook password protection Aspose.Cells | Save encrypted .xlsx using Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a workbook, fills it with data and a formula, calculates the formula, assigns a 256‑bit password, applies Microsoft Strong Cryptographic Provider encryption via SetEncryptionOptions, and saves the file as an encrypted .xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and add some sample data
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);
            sheet.Cells["A4"].PutValue("Total:");
            sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so the total is evaluated
            workbook.CalculateFormula();

            // Define a strong 256‑bit password (the password string itself can be any length;
            // Aspose.Cells will derive a 256‑bit key from it when using the strong provider)
            string password = "MyStrong256BitPassword!@#1234567890ABCDEF";

            // Assign the password to the workbook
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
            // Report any errors without suppressing them
            Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
