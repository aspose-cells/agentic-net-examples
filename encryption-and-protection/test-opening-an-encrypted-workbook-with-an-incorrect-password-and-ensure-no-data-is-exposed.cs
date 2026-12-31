using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for temporary files
        string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsDemo");
        Directory.CreateDirectory(tempFolder);
        string encryptedFile = Path.Combine(tempFolder, "EncryptedWorkbook.xlsx");

        // Step 1: Create a workbook with some data and protect it with a password
        CreateEncryptedWorkbook(encryptedFile, "CorrectPassword123");

        // Step 2: Attempt to open the encrypted workbook with an incorrect password
        Console.WriteLine("Attempting to open the encrypted workbook with an incorrect password...");

        LoadOptions loadOptions = new LoadOptions
        {
            // Intentionally wrong password
            Password = "WrongPassword"
        };

        Workbook openedWorkbook = null;
        bool exceptionThrown = false;

        try
        {
            openedWorkbook = new Workbook(encryptedFile, loadOptions);
        }
        catch (CellsException ex)
        {
            exceptionThrown = true;
            Console.WriteLine($"Expected exception caught: {ex.Message}");
        }
        catch (Exception ex)
        {
            exceptionThrown = true;
            Console.WriteLine($"Unexpected exception type caught: {ex.GetType().Name} - {ex.Message}");
        }

        // Step 3: Verify that no data is exposed
        if (exceptionThrown)
        {
            Console.WriteLine("Verification passed: Workbook could not be opened with an incorrect password.");
        }
        else
        {
            // If no exception, we must ensure that the workbook does not contain the original data.
            // This is a safety net; normally Aspose.Cells throws an exception for wrong passwords.
            Console.WriteLine("Warning: Workbook opened without exception. Verifying content...");

            try
            {
                Worksheet sheet = openedWorkbook?.Worksheets[0];
                string cellValue = sheet?.Cells["A1"]?.StringValue ?? "(null)";
                if (string.IsNullOrEmpty(cellValue))
                {
                    Console.WriteLine("Verification passed: No data exposed (cell is empty).");
                }
                else
                {
                    Console.WriteLine($"Verification failed: Data exposed! Cell A1 contains: {cellValue}");
                }
            }
            catch (Exception innerEx)
            {
                Console.WriteLine($"Error while inspecting workbook: {innerEx.Message}");
            }
        }

        // Cleanup temporary files
        try
        {
            if (File.Exists(encryptedFile))
                File.Delete(encryptedFile);
            if (Directory.Exists(tempFolder))
                Directory.Delete(tempFolder, true);
        }
        catch
        {
            // Ignored - cleanup is best‑effort
        }
    }

    /// <summary>
    /// Creates a simple workbook, writes a value to cell A1, sets a password, and saves it.
    /// </summary>
    /// <param name="filePath">Full path where the workbook will be saved.</param>
    /// <param name="password">Password to protect the workbook.</param>
    private static void CreateEncryptedWorkbook(string filePath, string password)
    {
        // Create a new workbook and add some data
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Cells["A1"].PutValue("Sensitive Data");

        // Protect the workbook with a password
        wb.Settings.Password = password;

        // Save the workbook
        wb.Save(filePath, SaveFormat.Xlsx);
        Console.WriteLine($"Encrypted workbook created at: {filePath}");
    }
}