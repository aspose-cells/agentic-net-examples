using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsEncryptionTest
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the test files
            string encryptedFilePath = Path.Combine(Directory.GetCurrentDirectory(), "encrypted.xlsx");
            string password = "Secret123";

            // -----------------------------------------------------------------
            // 1. Create a simple workbook with Aspose.Cells and encrypt it
            // -----------------------------------------------------------------
            try
            {
                // Create a new workbook and add some data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Hello");
                cells["B1"].PutValue(DateTime.Now);
                cells["C1"].PutValue(12345);

                // Set the password to encrypt the file
                workbook.Settings.Password = password;

                // Save the encrypted workbook
                workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Aspose.Cells: Encrypted workbook saved to '{encryptedFilePath}'.");
                Console.WriteLine($"IsEncrypted flag reported by Aspose.Cells: {workbook.Settings.IsEncrypted}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during Aspose.Cells encryption: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Attempt to open the encrypted file with EPPlus (third‑party)
            // -----------------------------------------------------------------
            // EPPlus and NPOI libraries are not referenced in this project.
            // The following sections are kept for illustration and will be
            // skipped if the required assemblies are unavailable.

            Console.WriteLine("\n--- EPPlus attempt (skipped) ---");
            try
            {
                // Placeholder: EPPlus code would go here if the package were referenced.
                Console.WriteLine("EPPlus library not available; skipping this test.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"EPPlus failed to open the encrypted file: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Attempt to open the encrypted file with NPOI (third‑party)
            // -----------------------------------------------------------------
            Console.WriteLine("\n--- NPOI attempt (skipped) ---");
            try
            {
                // Placeholder: NPOI code would go here if the package were referenced.
                Console.WriteLine("NPOI library not available; skipping this test.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"NPOI failed to open the encrypted file: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Clean up (optional)
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(encryptedFilePath))
                {
                    File.Delete(encryptedFilePath);
                    Console.WriteLine($"\nClean up: Deleted temporary file '{encryptedFilePath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
            }
        }
    }
}