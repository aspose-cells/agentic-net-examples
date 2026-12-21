// Title: Encrypt an Excel workbook with AES‑128 and AES‑256 using Aspose.Cells for .NET and compare the resulting file sizes
// Common Searches: how to set AES‑128 encryption for an .xlsx file with Aspose.Cells in C# | Aspose.Cells encrypt workbook with AES‑256 and verify password decryption | compare file size differences between AES‑128 and AES‑256 protected Excel files using .NET | C# example for selecting encryption key length in Aspose.Cells workbook | load a password‑protected Excel workbook with LoadOptions in Aspose.Cells
// Tags: AES‑128 workbook encryption Aspose.Cells | AES‑256 workbook encryption Aspose.Cells | encryption key length selection Aspose.Cells | encrypted Excel file size comparison .NET | password protected workbook loading Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AESComparisonDemo
{
    // The sample creates a simple workbook, saves two password‑protected copies—one encrypted with AES‑128 and another with AES‑256 using Aspose.Cells' StrongCryptographicProvider—outputs each file’s size, and then reloads each file with the same password via LoadOptions to confirm successful decryption.
    class Program
    {
        // Password used for both encryptions
        private const string EncryptionPassword = "StrongPass123";

        static void Main(string[] args)
        {
            try
            {
                // Create a sample workbook with some data
                Workbook originalWorkbook = CreateSampleWorkbook();

                // Paths for encrypted files
                string aes128Path = Path.Combine(Environment.CurrentDirectory, "Encrypted_AES128.xlsx");
                string aes256Path = Path.Combine(Environment.CurrentDirectory, "Encrypted_AES256.xlsx");

                // Encrypt with AES‑128
                EncryptWorkbook(originalWorkbook, aes128Path, EncryptionType.StrongCryptographicProvider, 128);
                Console.WriteLine($"AES‑128 encrypted file saved to: {aes128Path}");
                Console.WriteLine($"File size (AES‑128): {new FileInfo(aes128Path).Length} bytes");

                // Encrypt with AES‑256
                EncryptWorkbook(originalWorkbook, aes256Path, EncryptionType.StrongCryptographicProvider, 256);
                Console.WriteLine($"AES‑256 encrypted file saved to: {aes256Path}");
                Console.WriteLine($"File size (AES‑256): {new FileInfo(aes256Path).Length} bytes");

                // Verify that both files can be opened with the password
                VerifyDecryption(aes128Path, "AES‑128");
                VerifyDecryption(aes256Path, "AES‑256");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(1.20);
            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(0.80);
            cells["A4"].PutValue("Total");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate the formula so the total is stored
            wb.CalculateFormula();

            return wb;
        }

        private static void EncryptWorkbook(Workbook sourceWorkbook, string outputPath, EncryptionType encryptionType, int keyLength)
        {
            try
            {
                // Create a new workbook and copy the source into it
                Workbook wb = new Workbook();
                wb.Copy(sourceWorkbook);

                // Set password and encryption options
                wb.Settings.Password = EncryptionPassword;
                wb.SetEncryptionOptions(encryptionType, keyLength);

                // Ensure the directory exists
                string dir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }

                // Save the encrypted workbook
                wb.Save(outputPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error encrypting workbook to '{outputPath}': {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Attempts to open an encrypted workbook using the known password.
        /// Prints success or failure information.
        /// </summary>
        private static void VerifyDecryption(string filePath, string label)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"{label} file not found: {filePath}");
                    return;
                }

                LoadOptions loadOptions = new LoadOptions
                {
                    Password = EncryptionPassword
                };

                using (Workbook wb = new Workbook(filePath, loadOptions))
                {
                    // Simple verification: read a known cell value
                    string product = wb.Worksheets[0].Cells["A2"].StringValue;
                    Console.WriteLine($"{label} decryption succeeded. Sample cell A2 value: {product}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{label} decryption failed: {ex.Message}");
            }
        }
    }
}
