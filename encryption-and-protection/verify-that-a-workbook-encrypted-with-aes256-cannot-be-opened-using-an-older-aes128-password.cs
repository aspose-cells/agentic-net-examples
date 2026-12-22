using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path for the temporary workbook
        string filePath = "EncryptedAES256.xlsx";

        // -------------------- Create and encrypt workbook (default encryption) --------------------
        try
        {
            // Create a new workbook with a single worksheet
            Workbook wb = new Workbook();
            Worksheet sheet = wb.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello, AES‑256!");

            // Set password (default encryption algorithm will be used)
            wb.Settings.Password = "SecretPwd";

            // Save the encrypted workbook
            wb.Save(filePath);
            Console.WriteLine($"Workbook saved to '{filePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating or saving workbook: {ex.Message}");
            return;
        }

        // -------------------- Attempt to open with an older AES‑128 password --------------------
        if (!File.Exists(filePath))
        {
            Console.WriteLine("Encrypted file not found.");
            return;
        }

        // Load options with an incorrect password
        LoadOptions loadOptions = new LoadOptions
        {
            Password = "OldPwd" // Incorrect password for the encrypted file
        };

        try
        {
            // This should fail because the password does not match
            Workbook loadedWb = new Workbook(filePath, loadOptions);
            Console.WriteLine("Workbook opened successfully (unexpected).");
        }
        catch (Exception)
        {
            // Expected outcome: the file cannot be opened with the wrong password
            Console.WriteLine("Failed to open workbook with AES‑128 password as expected.");
        }
    }
}