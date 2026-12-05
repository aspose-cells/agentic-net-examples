// Title: Decrypt a password‑protected Excel workbook and verify cell A1 value using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load encrypted .xlsx with password and read cell value | How to open a password protected Excel file using Aspose.Cells LoadOptions in .NET | Validate data after decrypting an Excel workbook with Aspose.Cells C# | Aspose.Cells example for checking workbook integrity after decryption | Demonstrate failed opening of encrypted Excel when wrong password is supplied in C#
// Tags: Aspose.Cells decrypt encrypted workbook C# | LoadOptions password protected Excel .xlsx | verify cell value after workbook decryption | handle incorrect password Aspose.Cells | Excel workbook integrity check Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookDecryptionDemo
{
    // The sample creates a workbook, writes a known string to cell A1, encrypts it with a password, and saves it as an XLSX file. It then loads the encrypted file using LoadOptions with the correct password, reads cell A1 to confirm the original value, disposes the workbook, and finally shows that opening the file with an incorrect password throws an exception.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names and password
            const string encryptedFile = "encrypted_workbook.xlsx";
            const string password = "StrongPassword123";

            // Step 1: Create a workbook, add sample data, encrypt it, and save
            try
            {
                // Create a new workbook and access the first worksheet
                Workbook wbToEncrypt = new Workbook();
                Worksheet sheet = wbToEncrypt.Worksheets[0];

                // Put a known value into a cell for later integrity check
                const string expectedValue = "Confidential Data";
                sheet.Cells["A1"].PutValue(expectedValue);

                // Set the workbook encryption password
                wbToEncrypt.Settings.Password = password;

                // Save the encrypted workbook
                wbToEncrypt.Save(encryptedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook encrypted and saved to '{encryptedFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during encryption/saving: {ex.Message}");
                return;
            }

            // Step 2: Load the encrypted workbook using the correct password
            Workbook loadedWorkbook = null;
            try
            {
                LoadOptions loadOptions = new LoadOptions
                {
                    // Provide the password required to open the encrypted file
                    Password = password
                };

                loadedWorkbook = new Workbook(encryptedFile, loadOptions);
                Console.WriteLine("Workbook successfully opened with the provided password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open the encrypted workbook: {ex.Message}");
                return;
            }

            // Step 3: Verify data integrity by checking the known cell value
            try
            {
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                string actualValue = loadedSheet.Cells["A1"].StringValue;

                if (actualValue == "Confidential Data")
                {
                    Console.WriteLine("Data integrity check PASSED: Cell A1 contains the expected value.");
                }
                else
                {
                    Console.WriteLine($"Data integrity check FAILED: Expected 'Confidential Data' but found '{actualValue}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during data integrity verification: {ex.Message}");
            }
            finally
            {
                // Dispose workbook objects if needed (Aspose.Cells implements IDisposable in newer versions)
                if (loadedWorkbook is IDisposable disposableLoaded)
                {
                    disposableLoaded.Dispose();
                }
            }

            // Optional: Demonstrate that an incorrect password fails to open the file
            try
            {
                LoadOptions wrongOptions = new LoadOptions { Password = "WrongPassword" };
                Workbook wrongWorkbook = new Workbook(encryptedFile, wrongOptions);
                Console.WriteLine("Unexpectedly opened workbook with wrong password.");
                wrongWorkbook?.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"As expected, opening with an incorrect password failed: {ex.Message}");
            }
        }
    }
}
