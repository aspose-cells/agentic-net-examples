using System;
using System.IO;
using Aspose.Cells;

class WorkbookEncryptionDemo
{
    static void Main()
    {
        // Parameters
        string filePath = "encrypted.xlsx";
        string password = "StrongPassword123";

        try
        {
            // ---------- Create a new workbook ----------
            Workbook workbook = new Workbook();

            // Add some data to make the file non‑empty
            workbook.Worksheets[0].Cells["A1"].PutValue("Sensitive Data");

            // ---------- Set encryption password ----------
            // The Password property of WorkbookSettings encrypts the file
            workbook.Settings.Password = password;

            // ---------- Save the encrypted workbook ----------
            workbook.Save(filePath);
            Console.WriteLine($"Workbook saved and encrypted to '{filePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during workbook creation/encryption: {ex.Message}");
            return;
        }

        // Ensure the file exists before attempting to load it
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return;
        }

        try
        {
            // ---------- Load the encrypted workbook ----------
            // LoadOptions must contain the password to open the file
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password
            };

            Workbook loadedWorkbook = new Workbook(filePath, loadOptions);

            // ---------- Validate that the workbook was decrypted ----------
            Console.WriteLine("Workbook loaded successfully with the provided password.");

            // Optional: verify that the workbook content is accessible
            string cellValue = loadedWorkbook.Worksheets[0].Cells["A1"].StringValue;
            Console.WriteLine($"Decrypted cell A1 value: {cellValue}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during workbook loading/decryption: {ex.Message}");
        }
    }
}