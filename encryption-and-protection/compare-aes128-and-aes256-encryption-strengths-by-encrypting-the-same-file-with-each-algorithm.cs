// Title: Encrypt Excel workbooks with AES‑128 and AES‑256 using Aspose.Cells for .NET and compare key‑length strength
// Common Searches: C# Aspose.Cells encrypt an .xlsx file with AES-128 key length | How to set AES-256 encryption for an Excel workbook using Aspose.Cells .NET | Compare AES-128 vs AES-256 encryption strength in Aspose.Cells encrypted workbooks | Load password‑protected Excel file encrypted with AES-256 using Aspose.Cells LoadOptions | Sample code for creating two encrypted Excel files with different AES key sizes in C#
// Tags: Aspose.Cells SetEncryptionOptions AES-128 | Aspose.Cells SetEncryptionOptions AES-256 | Encrypt Excel workbook with AES key length C# | LoadOptions password protected workbook Aspose.Cells | AES key length strength comparison .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AESComparisonDemo
{
    // The example creates two Excel workbooks, inserts sample data, applies the same password, and encrypts one with AES‑128 and the other with AES‑256 via Workbook.SetEncryptionOptions. Each file is saved as Encrypted_AES128.xlsx and Encrypted_AES256.xlsx, then reopened using LoadOptions with the password to verify decryption, and finally outputs a brief comparison of the key lengths and their relative security.
    class Program
    {
        // Password used for both encrypted files
        private const string WorkbookPassword = "SecretPwd";

        // Sample data to place in the workbook
        private const string SampleCellAddress = "A1";
        private const string SampleCellValue = "Encryption Test";

        static void Main(string[] args)
        {
            try
            {
                // Create two encrypted workbooks: one with AES‑128 and one with AES‑256
                CreateAndSaveEncryptedWorkbook(128);
                CreateAndSaveEncryptedWorkbook(256);

                // Verify that both files can be opened with the correct password
                VerifyEncryptedWorkbook(128);
                VerifyEncryptedWorkbook(256);

                // Simple strength comparison output
                Console.WriteLine();
                Console.WriteLine("=== Strength Comparison ===");
                Console.WriteLine("AES‑128 uses a 128‑bit key (16 bytes).");
                Console.WriteLine("AES‑256 uses a 256‑bit key (32 bytes).");
                Console.WriteLine("A longer key provides a larger key space and is therefore considered stronger against brute‑force attacks.");
                Console.WriteLine("Both files were encrypted with the same password, but the underlying key length differs.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="keyLength">Key length in bits (128 or 256).</param>
        private static void CreateAndSaveEncryptedWorkbook(int keyLength)
        {
            // Validate key length
            if (keyLength != 128 && keyLength != 256)
                throw new ArgumentException("Key length must be either 128 or 256.", nameof(keyLength));

            // Create a fresh workbook and add sample data
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells[SampleCellAddress].PutValue(SampleCellValue);

            // Apply password protection
            wb.Settings.Password = WorkbookPassword;

            // Set encryption options: StrongCryptographicProvider with the requested key length
            wb.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, keyLength);

            // Determine output file name
            string outFile = $"Encrypted_AES{keyLength}.xlsx";

            // Save the encrypted workbook
            wb.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Saved '{outFile}' using AES‑{keyLength} encryption.");
        }

        /// <summary>
        /// Loads an encrypted workbook, verifies the password, and reads the sample cell.
        /// </summary>
        /// <param name="keyLength">Key length used during encryption (for file naming).</param>
        private static void VerifyEncryptedWorkbook(int keyLength)
        {
            string fileName = $"Encrypted_AES{keyLength}.xlsx";

            if (!File.Exists(fileName))
            {
                Console.WriteLine($"File '{fileName}' not found. Skipping verification.");
                return;
            }

            // Configure load options with the password
            LoadOptions loadOptions = new LoadOptions
            {
                Password = WorkbookPassword
            };

            try
            {
                // Load the encrypted workbook
                Workbook loadedWb = new Workbook(fileName, loadOptions);
                string cellValue = loadedWb.Worksheets[0].Cells[SampleCellAddress].StringValue;

                Console.WriteLine($"Successfully opened '{fileName}'. Cell {SampleCellAddress} = \"{cellValue}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open '{fileName}': {ex.Message}");
            }
        }
    }
}
