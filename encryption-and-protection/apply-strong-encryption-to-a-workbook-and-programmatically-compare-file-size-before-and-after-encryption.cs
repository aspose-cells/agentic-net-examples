using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Path to the original workbook (will be created if it does not exist)
            string originalPath = "sample.xlsx";

            // Ensure a workbook exists to work with
            if (!File.Exists(originalPath))
            {
                // Create a simple workbook with some data
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue("Hello, Aspose!");
                ws.Cells["B1"].PutValue(DateTime.Now);
                ws.Cells["A2"].PutValue(12345);
                // Set formula using the Formula property (PutFormula is not available)
                ws.Cells["B2"].Formula = "=SUM(A2,10)";
                wb.CalculateFormula();

                // Save the unencrypted workbook
                wb.Save(originalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Created sample workbook: {originalPath}");
            }

            // Get file size before encryption
            long sizeBefore = new FileInfo(originalPath).Length;
            Console.WriteLine($"Size before encryption: {sizeBefore} bytes");

            // Load the workbook
            Workbook workbook = new Workbook(originalPath);

            // Apply strong encryption by setting a robust password
            string strongPassword = "Str0ngP@ssw0rd!2026";
            workbook.Settings.Password = strongPassword;

            // Save the encrypted workbook
            string encryptedPath = "sample_encrypted.xlsx";
            workbook.Save(encryptedPath, SaveFormat.Xlsx);
            Console.WriteLine($"Encrypted workbook saved as: {encryptedPath}");

            // Verify that the workbook is indeed encrypted
            try
            {
                // Attempt to load without a password should fail
                if (File.Exists(encryptedPath))
                {
                    new Workbook(encryptedPath);
                    Console.WriteLine("Unexpected: workbook opened without a password.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Expected failure when opening without password: {ex.Message}");
            }

            // Load with the correct password to confirm it works
            LoadOptions loadOpts = new LoadOptions { Password = strongPassword };
            Workbook loadedEncrypted = new Workbook(encryptedPath, loadOpts);
            Console.WriteLine($"Loaded encrypted workbook. IsEncrypted flag: {loadedEncrypted.Settings.IsEncrypted}");

            // Get file size after encryption
            long sizeAfter = new FileInfo(encryptedPath).Length;
            Console.WriteLine($"Size after encryption: {sizeAfter} bytes");

            // Compare sizes and display the difference
            double percentChange = ((double)(sizeAfter - sizeBefore) / sizeBefore) * 100;
            Console.WriteLine($"Size change: {percentChange:F2}%");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}