using System;
using Aspose.Cells;

class Program
{
    // Simulated method to retrieve the password from a hardware security module (HSM)
    // In a real scenario, replace this with actual HSM SDK calls.
    static string GetPasswordFromHSM()
    {
        // Example: retrieve a secure password from HSM
        // For demonstration, we return a hard‑coded password.
        return "SecureHSMPassword123!";
    }

    static void Main()
    {
        // Retrieve the encryption password from the HSM
        string password = GetPasswordFromHSM();

        // ------------------- Create and encrypt workbook -------------------
        // Create a new workbook and add some data
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Cells["A1"].PutValue("Hello, Aspose.Cells!");
        sheet.Cells["A2"].PutValue(DateTime.Now);

        // Set the password for encryption
        workbook.Settings.Password = password;

        // Save the encrypted workbook to a file
        string encryptedFile = "EncryptedWorkbook.xlsx";
        workbook.Save(encryptedFile, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook encrypted and saved to '{encryptedFile}'.");

        // ------------------- Load and decrypt workbook -------------------
        // Load the workbook using the same password
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = password
        };
        Workbook loadedWorkbook = new Workbook(encryptedFile, loadOptions);

        // Verify decryption by reading a cell value
        Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
        string cellValue = loadedSheet.Cells["A1"].StringValue;
        Console.WriteLine($"Decrypted cell A1 value: '{cellValue}'");

        // Simple confirmation
        if (cellValue == "Hello, Aspose.Cells!")
        {
            Console.WriteLine("Decryption confirmed successfully.");
        }
        else
        {
            Console.WriteLine("Decryption failed or data corrupted.");
        }
    }
}