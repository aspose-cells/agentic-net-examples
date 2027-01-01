using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add sample data
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells["A1"].PutValue("Hello, World!");

            // Define a Unicode password
            string unicodePassword = "päßwörd🔒";

            // Apply password protection (encryption)
            wb.Settings.Password = unicodePassword;
            // Note: Encryption type defaults to Standard; no separate property needed.

            // Save the encrypted workbook
            string encryptedPath = "EncryptedWorkbook.xlsx";
            wb.Save(encryptedPath);

            // Ensure the file exists before attempting to load
            if (!File.Exists(encryptedPath))
                throw new FileNotFoundException($"The file '{encryptedPath}' was not found.");

            // Load the workbook using the same Unicode password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = unicodePassword
            };
            Workbook loadedWb = new Workbook(encryptedPath, loadOptions);

            // Verify decryption by reading the cell value
            string cellValue = loadedWb.Worksheets[0].Cells["A1"].StringValue;
            Console.WriteLine("Decrypted cell value: " + cellValue);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}