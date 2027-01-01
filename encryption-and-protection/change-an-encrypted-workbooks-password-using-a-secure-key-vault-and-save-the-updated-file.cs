// Title: Change password of an encrypted Excel workbook with Aspose.Cells for .NET using runtime‑retrieved credentials
// Common Searches: how to replace workbook password in an encrypted .xlsx using Aspose.Cells C# | load encrypted Excel file with old password and save with new password Aspose.Cells .NET | C# change Excel file encryption password from Azure Key Vault using Aspose.Cells | Aspose.Cells update workbook protection password using environment variables | re‑encrypt existing Excel workbook with a different password in C#
// Tags: Aspose.Cells change workbook password C# | load encrypted Excel workbook Aspose.Cells | save workbook with new encryption password Aspose.Cells | retrieve passwords from secure store C# | re‑encrypt Excel file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ChangeWorkbookPassword
{
    // The example loads an encrypted Excel workbook with the original password, replaces it with a new password retrieved at runtime (e.g., from a secure store), and saves the workbook to a new file using Aspose.Cells for .NET, handling missing files and exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – replace these values with your actual settings.
            // -----------------------------------------------------------------
            // Path to the encrypted workbook that you want to re‑password.
            string inputFilePath = "encrypted_input.xlsx";

            // Path where the workbook with the new password will be saved.
            string outputFilePath = "encrypted_output.xlsx";

            // Retrieve passwords from environment variables (replace with secure retrieval as needed).
            string oldPassword = Environment.GetEnvironmentVariable("OLD_PASSWORD");
            string newPassword = Environment.GetEnvironmentVariable("NEW_PASSWORD");

            if (string.IsNullOrWhiteSpace(oldPassword) || string.IsNullOrWhiteSpace(newPassword))
            {
                Console.WriteLine("Error: OLD_PASSWORD and NEW_PASSWORD environment variables must be set.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // Load the encrypted workbook using the old password.
                // -----------------------------------------------------------------
                var loadOptions = new LoadOptions { Password = oldPassword };

                if (!File.Exists(inputFilePath))
                {
                    Console.WriteLine($"Error: Input file not found at '{inputFilePath}'.");
                    return;
                }

                Workbook workbook = new Workbook(inputFilePath, loadOptions);
                Console.WriteLine($"Workbook loaded. IsEncrypted: {workbook.Settings.IsEncrypted}");

                // -----------------------------------------------------------------
                // Change the workbook password.
                // -----------------------------------------------------------------
                workbook.Settings.Password = newPassword;
                Console.WriteLine("Workbook password updated.");

                // -----------------------------------------------------------------
                // Save the workbook with the new password.
                // -----------------------------------------------------------------
                workbook.Save(outputFilePath);
                Console.WriteLine($"Workbook saved with new password to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while changing the workbook password:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
