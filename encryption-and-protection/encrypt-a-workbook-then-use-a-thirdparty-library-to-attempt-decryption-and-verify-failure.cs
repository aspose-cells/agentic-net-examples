using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add some data
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello, Aspose!");

            // Encrypt the workbook with a password
            workbook.Settings.Password = "SecretPassword";

            // Save the encrypted workbook
            string encryptedPath = "encrypted.xlsx";
            workbook.Save(encryptedPath, SaveFormat.Xlsx);
            Console.WriteLine($"Encrypted workbook saved to {encryptedPath}");

            // Ensure the encrypted file exists before attempting to open it
            if (!File.Exists(encryptedPath))
            {
                Console.WriteLine("Encrypted file not found.");
                return;
            }

            // Attempt to open the encrypted file without providing a password
            try
            {
                var loadOptions = new LoadOptions(); // No password set
                var loadedWorkbook = new Workbook(encryptedPath, loadOptions);
                Console.WriteLine("Unexpectedly succeeded in opening the encrypted file without a password.");
            }
            catch (Exception ex)
            {
                // Expected failure – verify that decryption did not succeed
                Console.WriteLine("Decryption failed as expected: " + ex.Message);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred: " + ex.Message);
        }
    }
}