using System;
using System.IO;
using Aspose.Cells;

namespace MyApp
{
    class ExcelLoader
    {
        /// <param name="filePath">Path to the encrypted Excel file.</param>
        /// <param name="password">Password to open the file.</param>
        public void LoadEncryptedWorkbook(string filePath, string password)
        {
            try
            {
                // Verify that the file exists before attempting to load it.
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Error: File not found - {filePath}");
                    return;
                }

                // Configure load options with the password for the encrypted workbook.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                // Load the workbook using the provided password.
                Workbook workbook = new Workbook(filePath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");
                // ... (additional processing can be placed here)
            }
            catch (CellsException ex)
            {
                // Determine if the exception is due to an invalid password.
                if (ex.Message.IndexOf("Invalid password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("Error: The provided password is incorrect.");
                }
                // Determine if the file appears to be corrupted.
                else if (ex.Message.IndexOf("corrupt", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("Error: The encrypted file appears to be corrupted.");
                }
                else
                {
                    Console.WriteLine($"Unexpected CellsException: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Catch any other unexpected exceptions.
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Example usage – replace with actual file path and password.
            string filePath = "encrypted.xlsx";
            string password = "myPassword";

            ExcelLoader loader = new ExcelLoader();
            loader.LoadEncryptedWorkbook(filePath, password);
        }
    }
}