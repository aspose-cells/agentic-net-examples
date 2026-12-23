// Title: Encrypt a newly created Excel workbook with a user‑provided password and save it as an AES‑128 protected XLSX using Aspose.Cells for .NET
// Common Searches: how to set a password for a new workbook using Aspose.Cells C# | save an Excel file with AES 128 encryption using Aspose.Cells .NET | apply strong encryption to a workbook before saving with Aspose.Cells | load a password‑protected XLSX file with Aspose.Cells in C# | prompt user for workbook encryption password in a console app Aspose.Cells
// Tags: Aspose.Cells workbook password encryption | AES‑128 encryption Aspose.Cells .NET | save encrypted XLSX Aspose.Cells | load password protected workbook C# | set workbook encryption options Aspose.Cells

using System;
using Aspose.Cells;

// The C# console program creates a new Workbook, adds sample data, prompts the user for a password, assigns it via workbook.Settings.Password, applies AES‑128 strong encryption with SetEncryptionOptions, saves the file as EncryptedWorkbook.xlsx, and then reloads the file using LoadOptions with the same password to verify successful encryption and data integrity.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add some sample data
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
            workbook.CalculateFormula();

            // Prompt user for encryption password
            Console.Write("Enter password to encrypt the workbook: ");
            string password = Console.ReadLine();

            if (string.IsNullOrEmpty(password))
            {
                Console.WriteLine("Password cannot be empty. Exiting.");
                return;
            }

            // Set the password for encryption
            workbook.Settings.Password = password;

            // Optional: set stronger encryption options (AES 128-bit)
            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

            // Save the encrypted workbook
            string encryptedFile = "EncryptedWorkbook.xlsx";
            workbook.Save(encryptedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook encrypted and saved as '{encryptedFile}'.");

            // Verify encryption by loading the file with the password
            LoadOptions loadOptions = new LoadOptions();
            loadOptions.Password = password;
            Workbook loadedWorkbook = new Workbook(encryptedFile, loadOptions);
            Console.WriteLine("Encrypted workbook loaded successfully with the provided password.");

            // Display a value from the loaded workbook to confirm data integrity
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
            Console.WriteLine($"Loaded cell B4 value (Total): {loadedSheet.Cells["B4"].StringValue}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
