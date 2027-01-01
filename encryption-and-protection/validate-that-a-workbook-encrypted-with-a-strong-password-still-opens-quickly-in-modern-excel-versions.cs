// Title: Measure the load time of a strongly password‑encrypted XLSX workbook with Aspose.Cells for .NET
// Common Searches: how to time opening an encrypted Excel file using Aspose.Cells in C# | benchmark decryption speed of a password protected XLSX with Aspose.Cells .NET | measure performance of loading a workbook protected by a 64‑character password in Aspose.Cells | C# code to verify that a strongly encrypted XLSX opens quickly in modern Excel | Aspose.Cells LoadOptions password performance test example
// Tags: Aspose.Cells load encrypted XLSX performance | C# measure workbook decryption time | strong password encryption Aspose.Cells | benchmark encrypted Excel file opening .NET | LoadOptions password timing Aspose.Cells

using System;
using System.Diagnostics;
using Aspose.Cells;

// The sample creates a 10,000‑cell XLSX workbook, applies a 64‑character strong password via Workbook.Settings.Password, saves it, confirms encryption, then reloads the file with LoadOptions.Password while measuring the elapsed time using Stopwatch, and finally validates the first cell value.
class Program
{
    static void Main(string[] args)
    {
        // Path for the temporary workbook
        string filePath = "EncryptedWorkbook.xlsx";

        // Define a strong password (64‑character random string)
        string strongPassword = "a9F$3kL!pQ2zX7vB8nM0rT5yW1sE4uJ6cDgHhIiKlMnOpQrStUvWxYz0123456789";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Fill 10,000 cells to make the file non‑trivial
            for (int row = 0; row < 100; row++)
            {
                for (int col = 0; col < 100; col++)
                {
                    sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // ------------------------------------------------------------
            // 2. Apply strong encryption password
            // ------------------------------------------------------------
            workbook.Settings.Password = strongPassword;

            // Optional: ensure the workbook is marked as encrypted (default is false)
            // workbook.Settings.IsDefaultEncrypted = true; // not required for password protection

            // Save the encrypted workbook
            workbook.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved encrypted to \"{filePath}\".");

            // ------------------------------------------------------------
            // 3. Verify that the workbook reports being encrypted
            // ------------------------------------------------------------
            bool isEncrypted = workbook.Settings.IsEncrypted;
            Console.WriteLine($"Workbook.IsEncrypted after save: {isEncrypted}");

            // ------------------------------------------------------------
            // 4. Measure the time required to open the encrypted workbook
            // ------------------------------------------------------------
            Stopwatch sw = Stopwatch.StartNew();

            LoadOptions loadOptions = new LoadOptions
            {
                // Provide the password so Aspose.Cells can decrypt the file
                Password = strongPassword
            };

            Workbook loadedWorkbook = new Workbook(filePath, loadOptions);
            sw.Stop();

            Console.WriteLine($"Time to load encrypted workbook: {sw.ElapsedMilliseconds} ms");

            // ------------------------------------------------------------
            // 5. Simple validation that the content is intact
            // ------------------------------------------------------------
            string sampleValue = loadedWorkbook.Worksheets[0].Cells[0, 0].StringValue;
            Console.WriteLine($"First cell value after load: \"{sampleValue}\"");

            // ------------------------------------------------------------
            // 6. Clean up (optional)
            // ------------------------------------------------------------
            // System.IO.File.Delete(filePath); // Uncomment to delete the file after test
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the encryption validation process:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
