// Title: Encrypt an Excel workbook with Microsoft Strong Cryptographic Provider (256‑bit) and password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set 256-bit strong encryption with password for XLSX | How to use StrongCryptographicProvider encryption in Aspose.Cells .NET | Saving an encrypted Excel file with password using Aspose.Cells | Load password‑protected workbook encrypted with StrongCryptographicProvider in C# | Apply Microsoft Strong Cryptographic Provider to workbook with Aspose.Cells API
// Tags: Aspose.Cells workbook strong encryption 256-bit | SetPassword and SetEncryptionOptions Aspose.Cells | Microsoft StrongCryptographicProvider Excel encryption | Encrypt XLSX file with password using Aspose.Cells | LoadOptions password protected workbook Aspose.Cells | Calculate formulas before encrypting workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsEncryptionDemo
{
    // The example creates a new workbook, fills it with sample data, calculates formulas, assigns a password, applies Microsoft Strong Cryptographic Provider encryption with a 256‑bit key via SetEncryptionOptions, saves the workbook as an XLSX file, and then reloads it using LoadOptions with the same password to verify that the encryption and password protection work correctly.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            const string encryptedFile = "EncryptedWorkbook.xlsx";
            const string password = "MyStrongPassword123!";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();

                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.25);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(0.95);
                cells["A4"].PutValue("Total");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is stored
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 2. Apply strong encryption (Microsoft Strong Cryptographic Provider)
                //    and assign a 256‑bit password
                // -------------------------------------------------
                // Set the password that will be required to open the file
                workbook.Settings.Password = password;

                // Configure encryption: StrongCryptographicProvider with a 256‑bit key
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

                // -------------------------------------------------
                // 3. Save the encrypted workbook
                // -------------------------------------------------
                workbook.Save(encryptedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with strong encryption to '{encryptedFile}'.");

                // -------------------------------------------------
                // 4. Verify encryption by loading the file with the password
                // -------------------------------------------------
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = password
                };

                Workbook loadedWorkbook = new Workbook(encryptedFile, loadOptions);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                string totalValue = loadedSheet.Cells["B4"].StringValue;

                Console.WriteLine($"Successfully loaded encrypted workbook. Total = {totalValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
