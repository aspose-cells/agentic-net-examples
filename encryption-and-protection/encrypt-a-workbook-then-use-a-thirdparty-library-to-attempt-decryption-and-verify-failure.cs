// Title: Encrypt an Excel workbook with a password using Aspose.Cells for .NET and confirm that opening it without the password raises an exception
// Common Searches: how to set a password on an Excel workbook using Aspose.Cells C# | Aspose.Cells C# load encrypted .xlsx without providing a password and get an exception | check workbook encryption status with Aspose.Cells Settings.IsEncrypted property | C# example of protecting an Excel file with a password and testing decryption failure | exception handling when opening a password‑protected Excel file with Aspose.Cells
// Tags: Aspose.Cells workbook password protection | C# open password‑protected Excel with Aspose.Cells | Workbook.Settings.Password usage | IsEncrypted property Aspose.Cells | exception handling encrypted workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionDemo
{
    // The sample creates a new Workbook, adds data, applies a password via Workbook.Settings.Password to encrypt the file, saves it as an Xlsx, then attempts to load the same file without a password. The expected exception is caught, and the code verifies that the workbook cannot be opened without the correct password.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the encrypted workbook
                string encryptedPath = Path.Combine(Directory.GetCurrentDirectory(), "encrypted.xlsx");

                // -----------------------------------------------------------------
                // 1. Create a workbook and encrypt it with a password using Aspose.Cells
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";
                sheet.Cells["A1"].PutValue("Secret Data");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // Set the password required to open the workbook
                workbook.Settings.Password = "Secret123";

                // Save the encrypted workbook
                workbook.Save(encryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved and encrypted at: {encryptedPath}");

                // Verify that Aspose.Cells reports the workbook as encrypted
                Console.WriteLine($"Aspose.Cells reports IsEncrypted = {workbook.Settings.IsEncrypted}");

                // -----------------------------------------------------------------
                // 2. Attempt to open the encrypted workbook without providing a password.
                //    This should fail and throw an exception.
                // -----------------------------------------------------------------
                bool decryptionFailed = false;

                if (File.Exists(encryptedPath))
                {
                    try
                    {
                        // Attempt to load the encrypted file without a password
                        Workbook openedWithoutPassword = new Workbook(encryptedPath);
                        // If no exception is thrown, the file was opened unexpectedly
                        Console.WriteLine("Unexpectedly opened the encrypted workbook without a password.");
                    }
                    catch (Exception ex)
                    {
                        // Expected path: an exception is thrown because the file is password‑protected
                        decryptionFailed = true;
                        Console.WriteLine("Failed to open encrypted workbook without a password (as expected).");
                        Console.WriteLine($"Exception type: {ex.GetType().FullName}");
                        Console.WriteLine($"Message: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("Encrypted workbook file not found.");
                }

                // -----------------------------------------------------------------
                // 3. Verify the result of the decryption attempt
                // -----------------------------------------------------------------
                if (decryptionFailed)
                {
                    Console.WriteLine("Verification succeeded: the workbook could not be opened without the password.");
                }
                else
                {
                    Console.WriteLine("Verification failed: the workbook was opened without the password.");
                }

                // Optional clean‑up
                // File.Delete(encryptedPath);
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors to prevent the program from crashing
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine($"{ex.GetType().FullName}: {ex.Message}");
            }
        }
    }
}
