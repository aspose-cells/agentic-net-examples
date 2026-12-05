// Title: Add fallback password retry logic for opening an encrypted Excel workbook with Aspose.Cells in C#
// Common Searches: c# Aspose.Cells load encrypted workbook when first password fails | how to retry opening a password‑protected Excel file with an alternate password using Aspose.Cells | exception handling for wrong password while loading an encrypted XLSX with Aspose.Cells | Aspose.Cells LoadOptions password retry pattern in C# | load encrypted Excel file with multiple passwords Aspose.Cells example
// Tags: fallback password handling Aspose.Cells | load encrypted workbook with alternate password | retry decryption using LoadOptions password | exception handling for password protected Excel | Aspose.Cells decrypt Excel with multiple passwords

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPasswordRetryDemo
{
    // The sample checks for an encrypted.xlsx file, tries to open it with a primary password via LoadOptions, catches any exception, switches the password to an alternate value, retries loading the workbook, and upon success reads the first worksheet name and cell A1 before saving the decrypted copy as decrypted_output.xlsx, with console logging at each step.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the encrypted Excel file. Ensure this file exists in the working directory.
            string encryptedFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "encrypted.xlsx");

            if (!File.Exists(encryptedFilePath))
            {
                Console.WriteLine($"Error: The file '{encryptedFilePath}' does not exist.");
                return;
            }

            // First and alternate passwords to try.
            string firstPassword = "wrongpass";
            string alternatePassword = "correctpass";

            // Prepare LoadOptions with the first password.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            loadOptions.Password = firstPassword;

            Workbook workbook = null;

            // Attempt to load the workbook with the first password.
            try
            {
                Console.WriteLine($"Attempting to open the workbook with the first password: '{firstPassword}'");
                workbook = new Workbook(encryptedFilePath, loadOptions);
                Console.WriteLine("Workbook opened successfully with the first password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open with the first password. Exception: {ex.Message}");

                // Retry with the alternate password.
                loadOptions.Password = alternatePassword;
                try
                {
                    Console.WriteLine($"Retrying with the alternate password: '{alternatePassword}'");
                    workbook = new Workbook(encryptedFilePath, loadOptions);
                    Console.WriteLine("Workbook opened successfully with the alternate password.");
                }
                catch (Exception ex2)
                {
                    Console.WriteLine($"Failed to open with the alternate password as well. Exception: {ex2.Message}");
                    Console.WriteLine("Unable to decrypt the workbook. Exiting.");
                    return;
                }
            }

            // At this point, 'workbook' is successfully loaded.
            // Perform a simple operation to demonstrate that the workbook is usable.
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"First worksheet name: {sheet.Name}");
                Console.WriteLine($"Cell A1 value: {sheet.Cells["A1"].StringValue}");

                // Save a copy of the decrypted workbook.
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "decrypted_output.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Decrypted workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
