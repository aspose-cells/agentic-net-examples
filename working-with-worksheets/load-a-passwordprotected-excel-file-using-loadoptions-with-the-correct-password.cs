using System;
using Aspose.Cells;

namespace LoadPasswordProtectedExcel
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the password‑protected Excel file.
            const string inputFile = "protected.xlsx";

            // The password that protects the workbook.
            const string password = "mySecretPassword";

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Create LoadOptions and set the password.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                // Load the workbook using the LoadOptions.
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // Simple verification – output the number of worksheets.
                Console.WriteLine($"Workbook loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // Optionally, read a cell value to prove the content is accessible.
                Worksheet firstSheet = workbook.Worksheets[0];
                Cell cellA1 = firstSheet.Cells["A1"];
                Console.WriteLine($"Cell A1 value: {cellA1.StringValue}");

                // Save the workbook without a password to demonstrate that it was opened correctly.
                const string outputFile = "unprotected.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without password as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}