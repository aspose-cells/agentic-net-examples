using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsEncryptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple workbook with some sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate a few cells
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(2.5);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(1.8);
                sheet.Cells["A4"].PutValue("Total:");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Ensure formulas are calculated before saving
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Save the workbook without any protection to a memory stream
                // ------------------------------------------------------------
                long unprotectedLength;
                using (MemoryStream unprotectedStream = new MemoryStream())
                {
                    workbook.Save(unprotectedStream, SaveFormat.Xlsx);
                    unprotectedLength = unprotectedStream.Length;
                    Console.WriteLine($"Unprotected workbook size: {unprotectedLength} bytes");
                }

                // ------------------------------------------------------------
                // 3. Apply encryption (password protection) to the workbook
                // ------------------------------------------------------------
                // Setting the Password property encrypts the file and requires the password to open it.
                workbook.Settings.Password = "SecretPassword123";

                // Verify that the workbook reports being encrypted
                Console.WriteLine($"Workbook IsEncrypted after setting password: {workbook.Settings.IsEncrypted}");

                // ------------------------------------------------------------
                // 4. Save the encrypted workbook to another memory stream
                // ------------------------------------------------------------
                long protectedLength;
                using (MemoryStream protectedStream = new MemoryStream())
                {
                    workbook.Save(protectedStream, SaveFormat.Xlsx);
                    protectedLength = protectedStream.Length;
                    Console.WriteLine($"Protected (encrypted) workbook size: {protectedLength} bytes");
                }

                // ------------------------------------------------------------
                // 5. Verify that encryption added overhead to the file size
                // ------------------------------------------------------------
                if (protectedLength > unprotectedLength)
                {
                    Console.WriteLine("Encryption overhead detected: protected file is larger than the unprotected file.");
                }
                else
                {
                    Console.WriteLine("Warning: protected file size is not larger than the unprotected file. Encryption overhead may be negligible for this small workbook.");
                }

                // ------------------------------------------------------------
                // 6. Optional: Demonstrate that the encrypted file can be opened with the password
                // ------------------------------------------------------------
                using (MemoryStream protectedStream = new MemoryStream())
                {
                    // Re‑save to obtain a stream we can reload
                    workbook.Save(protectedStream, SaveFormat.Xlsx);
                    protectedStream.Position = 0; // Reset for reading

                    // Load with correct password
                    LoadOptions loadOptions = new LoadOptions { Password = "SecretPassword123" };
                    Workbook loadedWorkbook = new Workbook(protectedStream, loadOptions);
                    Console.WriteLine($"Loaded workbook IsEncrypted: {loadedWorkbook.Settings.IsEncrypted}");
                    Console.WriteLine($"Loaded workbook first cell value: {loadedWorkbook.Worksheets[0].Cells["A1"].StringValue}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}