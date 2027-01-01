using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add sample data to the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";
            sheet.Cells["A1"].PutValue("Encrypted");
            sheet.Cells["B1"].PutValue("Workbook");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // Define a custom password
            string password = "MyStrongPassword!2026";

            // Apply the password to the workbook
            workbook.Settings.Password = password;

            // Set AES‑256 encryption (StrongCryptographicProvider with 256‑bit key)
            workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);

            // Save the encrypted workbook
            string outputPath = "EncryptedWorkbook.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully encrypted with AES‑256 and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}