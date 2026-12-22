using System;
using Aspose.Cells;

class WorkbookEncryptionDemo
{
    static void Main()
    {
        // Path for the encrypted workbook
        string filePath = "EncryptedWorkbook.xlsx";

        // ------------------- Create and encrypt workbook -------------------
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Add some data to the first worksheet
        workbook.Worksheets[0].Cells["A1"].PutValue("Sensitive Data");

        // Set a password to encrypt the workbook
        workbook.Settings.Password = "MySecretPassword";

        // Save the encrypted workbook
        workbook.Save(filePath, SaveFormat.Xlsx);

        // ------------------- Attempt to open without password -------------------
        try
        {
            // Loading without providing a password should throw an exception
            Workbook loadWithoutPassword = new Workbook(filePath);
            Console.WriteLine("ERROR: Workbook opened without password (unexpected).");
        }
        catch (Exception ex)
        {
            // Expected failure: the workbook is password protected
            Console.WriteLine("Expected failure when opening without password: " + ex.Message);
        }

        // ------------------- Open with correct password -------------------
        // Prepare load options with the correct password
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = "MySecretPassword"
        };

        // Load the workbook using the password
        Workbook loadWithPassword = new Workbook(filePath, loadOptions);
        Console.WriteLine("Workbook opened successfully with password.");

        // Optional: verify content
        string cellValue = loadWithPassword.Worksheets[0].Cells["A1"].StringValue;
        Console.WriteLine("Cell A1 value: " + cellValue);
    }
}