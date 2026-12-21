// Title: Encrypt an Excel workbook with a password using Aspose.Cells for .NET and verify that opening it without the password fails
// Common Searches: Aspose.Cells C# encrypt workbook with password and save as xlsx | how to test that a password‑protected Excel file cannot be opened without a password using Aspose.Cells | C# load encrypted Excel file with LoadOptions password Aspose.Cells example | Aspose.Cells exception when opening password protected workbook without providing password | verify workbook encryption failure when password omitted Aspose.Cells .NET
// Tags: encrypt workbook password Aspose.Cells | open encrypted xlsx without password exception | load encrypted workbook with LoadOptions password | validate Excel file protection Aspose.Cells | C# workbook encryption verification

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a simple workbook, applies Settings.Password to encrypt it, saves the file, then attempts to open the encrypted file without a password to trigger an exception, confirming protection. Finally, it demonstrates successful decryption by loading the workbook with LoadOptions that supply the correct password.
class Program
{
    static void Main()
    {
        // Path for the encrypted workbook
        const string encryptedFile = "EncryptedWorkbook.xlsx";
        const string password = "Secret123";

        // -------------------------------------------------
        // 1. Create a simple workbook and encrypt it
        // -------------------------------------------------
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";
            ws.Cells["A1"].PutValue("Sample");
            ws.Cells["B1"].PutValue(123);

            // Set workbook password (encryption)
            wb.Settings.Password = password;

            // Save the encrypted workbook
            wb.Save(encryptedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved and encrypted as \"{encryptedFile}\" with password \"{password}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during workbook creation/encryption:");
            Console.WriteLine($"Message: {ex.Message}");
            return;
        }

        // -------------------------------------------------
        // 2. Attempt to open the encrypted workbook without providing a password
        // -------------------------------------------------
        try
        {
            if (!File.Exists(encryptedFile))
                throw new FileNotFoundException($"File \"{encryptedFile}\" not found.");

            // This constructor tries to open the file without any password
            Workbook wbWithoutPassword = new Workbook(encryptedFile);
            // If we reach this line, the file was opened without password which is unexpected
            Console.WriteLine("ERROR: Workbook opened without a password. Encryption failed.");
        }
        catch (Exception ex)
        {
            // Expected path: an exception is thrown because the password is required
            Console.WriteLine("Expected failure when opening without password:");
            Console.WriteLine($"Message: {ex.Message}");
        }

        // -------------------------------------------------
        // 3. Verify that providing the correct password works
        // -------------------------------------------------
        try
        {
            if (!File.Exists(encryptedFile))
                throw new FileNotFoundException($"File \"{encryptedFile}\" not found.");

            // LoadOptions allows us to supply the password
            LoadOptions loadOptions = new LoadOptions
            {
                Password = password
            };
            Workbook wbWithPassword = new Workbook(encryptedFile, loadOptions);
            Console.WriteLine("Workbook successfully opened with the correct password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Unexpected error when opening with the correct password:");
            Console.WriteLine($"Message: {ex.Message}");
        }
    }
}
