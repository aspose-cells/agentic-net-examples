using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the encrypted workbook file
        string filePath = "encrypted.xlsx";

        // Verify that the file exists to avoid FileNotFoundException
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: The file \"{filePath}\" was not found.");
            return;
        }

        // Password required to open the workbook
        string password = "myPassword";

        // Set load options with the password for decryption
        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
        {
            Password = password
        };

        try
        {
            // Start measuring time
            Stopwatch stopwatch = Stopwatch.StartNew();

            // Open the encrypted workbook using the load options
            Workbook workbook = new Workbook(filePath, loadOptions);

            // Stop measuring time
            stopwatch.Stop();

            // Log the elapsed time (in milliseconds)
            Console.WriteLine($"Time taken to open encrypted workbook: {stopwatch.ElapsedMilliseconds} ms");
        }
        catch (CellsException ex)
        {
            // Handle errors related to loading the workbook (e.g., invalid password)
            Console.WriteLine($"Failed to open workbook: {ex.Message}");
        }
        catch (Exception ex)
        {
            // Handle any other unexpected errors
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }
}