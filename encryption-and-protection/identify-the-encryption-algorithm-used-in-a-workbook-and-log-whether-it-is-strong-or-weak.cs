using System;
using System.IO;
using Aspose.Cells;

class WorkbookEncryptionChecker
{
    static void Main()
    {
        // Path to the encrypted workbook
        string workbookPath = "encrypted.xlsx";

        // Verify that the file exists to avoid FileNotFoundException
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: The file \"{workbookPath}\" was not found.");
            return;
        }

        // Password required to open the workbook
        string password = "yourPassword";

        try
        {
            // Load the workbook with the password using LoadOptions
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password
            };

            // Open the workbook
            Workbook workbook = new Workbook(workbookPath, loadOptions);

            // NOTE: Aspose.Cells does not expose the encryption algorithm directly after loading.
            // The workbook has been opened successfully, which implies the password is correct.
            Console.WriteLine("Workbook opened successfully with the provided password.");

            // If needed, you can save the workbook with a different encryption algorithm using EncryptionOptions.
            // Example (commented out):
            // var saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx);
            // saveOptions.Password = "newPassword";
            // saveOptions.EncryptionAlgorithm = EncryptionAlgorithm.AES256;
            // workbook.Save("decrypted.xlsx", saveOptions);
        }
        catch (Exception ex)
        {
            // Handle any errors that occur during loading (e.g., wrong password, corrupted file)
            Console.WriteLine($"An error occurred while opening the workbook: {ex.Message}");
        }
    }
}