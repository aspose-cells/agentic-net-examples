// Title: C# example to confirm that an Aspose.Cells workbook encrypted with a password cannot be opened without the correct password
// Common Searches: Aspose.Cells C# test opening encrypted Excel file without providing a password | how to catch password‑required exception when loading a password‑protected workbook in Aspose.Cells | validate that an encrypted workbook is unreadable with a wrong password using Aspose.Cells | C# code to check the IsEncrypted flag after saving a workbook with a password in Aspose.Cells | LoadOptions wrong password example for Aspose.Cells workbook | verify Excel file password protection programmatically with Aspose.Cells C#
// Tags: Aspose.Cells workbook password encryption | LoadOptions password mismatch handling | IsEncrypted property verification | opening encrypted Excel without password | password protection validation Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookEncryptionValidation
{
    // The sample creates a plain workbook, encrypts it by setting Settings.Password, and saves the encrypted file. It confirms the IsEncrypted flag, then attempts to open the encrypted file without a password and with an incorrect password, both of which raise exceptions. Finally, it opens the file with the correct password, reads a cell value, and verifies successful decryption.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the test files
            const string encryptedFilePath = "EncryptedWorkbook.xlsx";
            const string plainFilePath = "PlainWorkbook.xlsx";

            // ------------------------------------------------------------
            // Step 1: Create a simple workbook and save it without encryption
            // ------------------------------------------------------------
            Workbook plainWorkbook = new Workbook();
            Worksheet plainSheet = plainWorkbook.Worksheets[0];
            plainSheet.Name = "Data";
            plainSheet.Cells["A1"].PutValue("Secret Message");
            plainWorkbook.Save(plainFilePath);
            Console.WriteLine($"Plain workbook saved to '{plainFilePath}'.");
            plainWorkbook.Dispose();

            // ------------------------------------------------------------
            // Step 2: Load the plain workbook, apply password protection, and save encrypted version
            // ------------------------------------------------------------
            Workbook workbookToEncrypt = new Workbook(plainFilePath);
            // Set the password that will encrypt the file
            workbookToEncrypt.Settings.Password = "StrongPassword123!";
            // Save the encrypted workbook
            workbookToEncrypt.Save(encryptedFilePath);
            Console.WriteLine($"Encrypted workbook saved to '{encryptedFilePath}'.");
            // Verify that the workbook reports being encrypted
            Console.WriteLine($"IsEncrypted flag after saving: {workbookToEncrypt.Settings.IsEncrypted}");
            workbookToEncrypt.Dispose();

            // ------------------------------------------------------------
            // Step 3: Attempt to open the encrypted workbook without providing a password
            // This simulates a third‑party viewer that lacks decryption support.
            // ------------------------------------------------------------
            try
            {
                Console.WriteLine("\nAttempting to open encrypted workbook WITHOUT password...");
                Workbook withoutPassword = new Workbook(encryptedFilePath);
                // If no exception, try to read a cell (should not happen)
                string value = withoutPassword.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Unexpectedly read cell value: {value}");
                withoutPassword.Dispose();
            }
            catch (Exception ex)
            {
                // Expected path: an exception indicating that a password is required
                Console.WriteLine($"Expected failure: {ex.Message}");
            }

            // ------------------------------------------------------------
            // Step 4: Attempt to open the encrypted workbook with an incorrect password
            // ------------------------------------------------------------
            try
            {
                Console.WriteLine("\nAttempting to open encrypted workbook with WRONG password...");
                LoadOptions wrongPasswordOptions = new LoadOptions { Password = "WrongPassword" };
                Workbook wrongPasswordWorkbook = new Workbook(encryptedFilePath, wrongPasswordOptions);
                // If no exception, try to read a cell (should not happen)
                string value = wrongPasswordWorkbook.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Unexpectedly read cell value with wrong password: {value}");
                wrongPasswordWorkbook.Dispose();
            }
            catch (Exception ex)
            {
                // Expected failure due to password mismatch
                Console.WriteLine($"Expected failure with wrong password: {ex.Message}");
            }

            // ------------------------------------------------------------
            // Step 5: Open the encrypted workbook with the correct password
            // ------------------------------------------------------------
            try
            {
                Console.WriteLine("\nOpening encrypted workbook with CORRECT password...");
                LoadOptions correctPasswordOptions = new LoadOptions { Password = "StrongPassword123!" };
                Workbook decryptedWorkbook = new Workbook(encryptedFilePath, correctPasswordOptions);
                string decryptedValue = decryptedWorkbook.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Successfully decrypted. Cell A1 value: \"{decryptedValue}\"");
                Console.WriteLine($"IsEncrypted flag after loading with password: {decryptedWorkbook.Settings.IsEncrypted}");
                decryptedWorkbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error while opening with correct password: {ex.Message}");
            }

            // Cleanup: optionally delete the test files (uncomment if desired)
            // System.IO.File.Delete(plainFilePath);
            // System.IO.File.Delete(encryptedFilePath);
        }
    }
}
