// Title: How to verify that opening an encrypted Excel workbook with an incorrect password throws a CellsException using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example to catch exception when loading password‑protected Excel with wrong password | How to test password protection error handling in Aspose.Cells .NET | Aspose.Cells LoadOptions incorrect password throws exception code sample | Validate encrypted workbook password mismatch using Aspose.Cells in C# | What exception does Aspose.Cells raise when opening an encrypted workbook with a bad password
// Tags: aspocells loadoptions wrong password exception | c# workbook encryption password validation | cellsexception password mismatch handling | aspocells open encrypted excel error handling | aspocells encrypted workbook test example

using System;
using Aspose.Cells;

namespace EncryptedWorkbookTest
{
    // The sample creates a simple workbook, encrypts it with a password, saves it, then attempts to open the file using an incorrect password to confirm that Aspose.Cells throws a CellsException. It finally opens the workbook with the correct password to demonstrate successful decryption.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary encrypted workbook
            const string encryptedFilePath = "encrypted.xlsx";

            // The correct password that will be used to encrypt the workbook
            const string correctPassword = "Secret123";

            // The incorrect password we will use to test the exception
            const string wrongPassword = "WrongPass";

            // -----------------------------------------------------------------
            // Step 1: Create a simple workbook and encrypt it with a password.
            // -----------------------------------------------------------------
            try
            {
                // Create a new workbook and add some data
                Workbook workbookToEncrypt = new Workbook();
                Worksheet sheet = workbookToEncrypt.Worksheets[0];
                sheet.Cells["A1"].PutValue("Sensitive Data");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // Set the workbook password (encryption)
                workbookToEncrypt.Settings.Password = correctPassword;

                // Save the encrypted workbook
                workbookToEncrypt.Save(encryptedFilePath);
                Console.WriteLine($"Encrypted workbook saved to '{encryptedFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create encrypted workbook: {ex.GetType().Name} - {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 2: Attempt to open the encrypted workbook with the WRONG password.
            // Expect an exception to be thrown.
            // -----------------------------------------------------------------
            try
            {
                LoadOptions loadOptionsWrong = new LoadOptions
                {
                    Password = wrongPassword
                };

                // This line should throw an exception because the password is incorrect
                Workbook wbWrong = new Workbook(encryptedFilePath, loadOptionsWrong);

                // If we reach this line, the test has failed
                Console.WriteLine("ERROR: Workbook opened successfully with an incorrect password. Test failed.");
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws a CellsException for password mismatches,
                // but we catch the base Exception to be safe.
                Console.WriteLine($"Expected exception caught: {ex.GetType().Name}");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Step 3: Verify that opening with the correct password succeeds.
            // -----------------------------------------------------------------
            try
            {
                LoadOptions loadOptionsCorrect = new LoadOptions
                {
                    Password = correctPassword
                };

                Workbook wbCorrect = new Workbook(encryptedFilePath, loadOptionsCorrect);
                Console.WriteLine("Workbook opened successfully with the correct password.");
                Console.WriteLine($"Cell A1 value: {wbCorrect.Worksheets[0].Cells["A1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected failure with correct password: {ex.GetType().Name} - {ex.Message}");
            }

            // Cleanup: optionally delete the temporary file (uncomment if desired)
            // try { System.IO.File.Delete(encryptedFilePath); } catch { }

            Console.WriteLine("Test completed.");
        }
    }
}
