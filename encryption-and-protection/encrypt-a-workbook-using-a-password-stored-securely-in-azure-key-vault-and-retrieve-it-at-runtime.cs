using System;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main()
        {
            try
            {
                // Retrieve password from environment variable or use a fallback value
                string password = Environment.GetEnvironmentVariable("WORKBOOK_PASSWORD") ?? "defaultPassword";

                // Create a new workbook and add data
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Hello, Aspose!");

                // Set workbook password to encrypt the file
                workbook.Settings.Password = password;

                string outputPath = "EncryptedWorkbook.xlsx";

                // Save the encrypted workbook to disk
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}