using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths and password
        string filePath = "encrypted.xlsx";
        string password = "Secret123";

        try
        {
            // -------------------------------------------------
            // 1. Create a workbook, add some data and encrypt it
            // -------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello, Aspose.Cells!");
            sheet.Cells["B2"].PutValue(DateTime.Now);

            // Set the workbook password – this encrypts the file when saved
            workbook.Settings.Password = password;

            // Save the encrypted workbook
            workbook.Save(filePath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved and encrypted to \"{filePath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during workbook creation/saving: {ex.Message}");
            return;
        }

        // -------------------------------------------------
        // 2. Attempt to open the file without a password (should fail)
        // -------------------------------------------------
        try
        {
            Workbook withoutPwd = new Workbook(filePath);
            Console.WriteLine("Unexpectedly opened the encrypted file without a password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Expected failure when opening without password: " + ex.Message);
        }

        // -------------------------------------------------
        // 3. Open the file with the correct password
        // -------------------------------------------------
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File \"{filePath}\" not found.");
            return;
        }

        try
        {
            LoadOptions loadOptions = new LoadOptions
            {
                Password = password
            };

            Workbook loadedWorkbook = new Workbook(filePath, loadOptions);
            Console.WriteLine("Workbook successfully opened with the correct password.");

            // -------------------------------------------------
            // 4. Verify the encryption status of the opened workbook
            // -------------------------------------------------
            bool isEncrypted = loadedWorkbook.Settings.IsEncrypted;
            Console.WriteLine($"Is the workbook encrypted? {isEncrypted}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook with password: {ex.Message}");
        }

        // End of demonstration
        Console.WriteLine("Validation completed.");
    }
}