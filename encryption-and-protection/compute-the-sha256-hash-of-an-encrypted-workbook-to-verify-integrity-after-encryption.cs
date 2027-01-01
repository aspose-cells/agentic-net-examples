using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;

namespace AsposeCellsSha256Demo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the original and encrypted workbooks
            const string sourcePath = "input.xlsx";
            const string encryptedPath = "encrypted.xlsx";

            // Password used for encryption
            const string password = "Secret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Ensure a source workbook exists (create a simple one if not)
                // ------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    var wb = new Workbook();
                    var ws = wb.Worksheets[0];
                    ws.Cells["A1"].PutValue("Sample Data");
                    ws.Cells["B1"].PutValue(42);
                    ws.Cells["A2"].PutValue(DateTime.Now);
                    wb.Save(sourcePath);
                    Console.WriteLine($"Created sample workbook: {sourcePath}");
                }

                // ------------------------------------------------------------
                // 2. Load the workbook and encrypt it while saving
                // ------------------------------------------------------------
                var workbook = new Workbook(sourcePath);

                // Set password for the workbook (OOXML format supports password protection)
                workbook.Settings.Password = password;

                // Save the encrypted workbook
                workbook.Save(encryptedPath);
                Console.WriteLine($"Workbook saved encrypted to: {encryptedPath}");

                // ------------------------------------------------------------
                // 3. Compute SHA‑256 hash of the encrypted file
                // ------------------------------------------------------------
                if (File.Exists(encryptedPath))
                {
                    byte[] encryptedBytes = File.ReadAllBytes(encryptedPath);
                    using (SHA256 sha256 = SHA256.Create())
                    {
                        byte[] hashBytes = sha256.ComputeHash(encryptedBytes);
                        string hashString = BitConverter.ToString(hashBytes).Replace("-", "").ToLowerInvariant();
                        Console.WriteLine($"SHA‑256 hash of encrypted workbook: {hashString}");
                    }
                }
                else
                {
                    Console.WriteLine($"Encrypted file not found: {encryptedPath}");
                }

                // ------------------------------------------------------------
                // 4. (Optional) Verify that the encrypted workbook can be opened
                // ------------------------------------------------------------
                var loadOptions = new LoadOptions
                {
                    Password = password
                };
                var loadedWorkbook = new Workbook(encryptedPath, loadOptions);
                Console.WriteLine("Encrypted workbook opened successfully with the provided password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }
    }
}