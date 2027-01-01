// Title: Encrypt an XLSX workbook with a user‑defined password using AES‑256 via Aspose.Cells for .NET (C#)
// Common Searches: C# how to set a password and AES‑256 encryption on an Excel workbook using Aspose.Cells | Aspose.Cells encrypt XLSX with user supplied password StrongCryptographicProvider 256‑bit | Save encrypted Excel file with AES‑256 in .NET Aspose.Cells example | Apply workbook.Settings.Password and SetEncryptionOptions for AES‑256 in C# | Encrypt Excel workbook programmatically with Aspose.Cells and prompt for password
// Tags: StrongCryptographicProvider encryption mode for workbook | Workbook.Settings.Password for opening protection | SaveFormat.Xlsx encrypted file output | AES‑256 workbook protection using Aspose.Cells | interactive password prompt before workbook save

using System;
using Aspose.Cells;

// The C# program prompts the user for a password, creates a sample workbook with data and a formula, calculates the formula, assigns the password to Workbook.Settings.Password, enables AES‑256 encryption via SetEncryptionOptions using the StrongCryptographicProvider, and saves the encrypted workbook as EncryptedWorkbook.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Prompt the user for a password
            Console.Write("Enter password to encrypt the workbook (AES‑256): ");
            string password = Console.ReadLine();

            if (string.IsNullOrEmpty(password))
            {
                Console.WriteLine("Password cannot be empty. Exiting.");
                return;
            }

            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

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

            // Set the password for opening the file
            workbook.Settings.Password = password;

            // Apply AES‑256 encryption (Strong Cryptographic Provider with 256‑bit key)
            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

            // Define output file name
            string outputPath = "EncryptedWorkbook.xlsx";

            // Save the workbook with encryption
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook encrypted with AES‑256 and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while encrypting the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
