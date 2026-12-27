using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionSizeTest
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary files
            string originalPath = "original.xlsx";
            string encryptedPath = "encrypted.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a simple workbook with some data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a few rows to make the file non‑trivial
                for (int row = 0; row < 100; row++)
                {
                    cells[row, 0].PutValue($"Item {row + 1}");
                    cells[row, 1].PutValue(row * 10.5);
                }

                // -------------------------------------------------
                // 2. Save the workbook without encryption
                // -------------------------------------------------
                workbook.Save(originalPath, SaveFormat.Xlsx);
                long originalSize = new FileInfo(originalPath).Length;
                Console.WriteLine($"Unencrypted file saved as '{originalPath}' – Size: {originalSize} bytes");

                // -------------------------------------------------
                // 3. Apply encryption settings
                // -------------------------------------------------
                // Set password
                workbook.Settings.Password = "SecretPassword123";
                // Set encryption type (AES‑256) and key length
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

                // -------------------------------------------------
                // 4. Save the workbook with encryption
                // -------------------------------------------------
                workbook.Save(encryptedPath, SaveFormat.Xlsx);
                long encryptedSize = new FileInfo(encryptedPath).Length;
                Console.WriteLine($"Encrypted file saved as '{encryptedPath}' – Size: {encryptedSize} bytes");

                // -------------------------------------------------
                // 5. Compare sizes
                // -------------------------------------------------
                long difference = encryptedSize - originalSize;
                Console.WriteLine();
                Console.WriteLine("=== Size Comparison ===");
                Console.WriteLine($"Original (unencrypted): {originalSize} bytes");
                Console.WriteLine($"Encrypted:               {encryptedSize} bytes");
                Console.WriteLine($"Difference (encrypted - original): {difference} bytes");

                // -------------------------------------------------
                // 6. Verify that the encrypted file can be opened with the password
                // -------------------------------------------------
                try
                {
                    if (File.Exists(encryptedPath))
                    {
                        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                        {
                            Password = "SecretPassword123"
                        };
                        Workbook encryptedWorkbook = new Workbook(encryptedPath, loadOptions);
                        Console.WriteLine("Successfully opened the encrypted workbook with the password.");
                    }
                    else
                    {
                        Console.WriteLine($"Encrypted file '{encryptedPath}' not found.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to open encrypted workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.ToString());
            }
            finally
            {
                // Clean up temporary files (uncomment if you want automatic deletion)
                // if (File.Exists(originalPath)) File.Delete(originalPath);
                // if (File.Exists(encryptedPath)) File.Delete(encryptedPath);
            }
        }
    }
}