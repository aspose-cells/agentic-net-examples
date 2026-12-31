using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path for the temporary encrypted workbook
        string encryptedFilePath = Path.Combine(Path.GetTempPath(), "EncryptedWorkbook.xlsx");

        // -----------------------------------------------------------------
        // Step 1: Create a simple workbook and save it with a password.
        // -----------------------------------------------------------------
        try
        {
            // Create a new workbook and add some data
            Workbook wbToEncrypt = new Workbook();
            Worksheet ws = wbToEncrypt.Worksheets[0];
            ws.Cells["A1"].PutValue("Hello");
            ws.Cells["B1"].PutValue("World");

            // Set the workbook password (this encrypts the file)
            wbToEncrypt.Settings.Password = "CorrectPassword123";

            // Save the workbook as an encrypted file
            wbToEncrypt.Save(encryptedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Encrypted workbook created at: {encryptedFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to create encrypted workbook:");
            Console.WriteLine($"Exception Type: {ex.GetType()}");
            Console.WriteLine($"Message: {ex.Message}");
            Console.WriteLine($"StackTrace: {ex.StackTrace}");
            return;
        }

        // -----------------------------------------------------------------
        // Step 2: Attempt to open the encrypted workbook with an incorrect password.
        // -----------------------------------------------------------------
        try
        {
            // Ensure the file exists before attempting to load
            if (!File.Exists(encryptedFilePath))
                throw new FileNotFoundException("Encrypted workbook file not found.", encryptedFilePath);

            // Prepare load options with a wrong password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = "WrongPassword!"
            };

            // This line is expected to throw an exception because the password is incorrect
            Workbook wbLoaded = new Workbook(encryptedFilePath, loadOptions);

            // If no exception, print a message (unlikely)
            Console.WriteLine("Workbook opened successfully (unexpected).");
        }
        catch (Exception ex)
        {
            // Capture and display detailed exception information
            Console.WriteLine("Failed to open encrypted workbook with incorrect password.");
            Console.WriteLine($"Exception Type: {ex.GetType()}");
            Console.WriteLine($"Message: {ex.Message}");
            Console.WriteLine($"StackTrace: {ex.StackTrace}");
        }
        finally
        {
            // Clean up the temporary file
            try
            {
                if (File.Exists(encryptedFilePath))
                {
                    File.Delete(encryptedFilePath);
                    Console.WriteLine("Temporary encrypted file deleted.");
                }
            }
            catch (Exception cleanupEx)
            {
                Console.WriteLine("Error during cleanup:");
                Console.WriteLine($"Exception Type: {cleanupEx.GetType()}");
                Console.WriteLine($"Message: {cleanupEx.Message}");
            }
        }
    }
}