using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the encrypted workbook
        string filePath = "encrypted.xlsx";

        // Password to validate
        string password = "myPassword";

        // Ensure the file exists before attempting to load it
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return;
        }

        bool isPasswordCorrect = false;

        try
        {
            // Set load options with the supplied password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password
            };

            // Attempt to load the workbook; if the password is incorrect,
            // Aspose.Cells throws a CellsException
            Workbook workbook = new Workbook(filePath, loadOptions);
            isPasswordCorrect = true; // Loaded successfully, password is correct
        }
        catch (CellsException)
        {
            // Password is invalid (or other workbook-related issue)
            isPasswordCorrect = false;
        }
        catch (Exception ex)
        {
            // Handle other unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
            return;
        }

        Console.WriteLine(isPasswordCorrect ? "Password is correct." : "Invalid password.");
    }
}