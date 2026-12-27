// Title: Decrypt a password‑protected XLSX workbook and save it as an unencrypted XLSX using Aspose.Cells for .NET while preserving formulas and formatting
// Common Searches: C# Aspose.Cells load password protected XLSX and export without password | How to remove encryption from an Excel file with Aspose.Cells .NET | Decrypt an encrypted XLSX file while keeping formulas using Aspose.Cells | Save an encrypted workbook as a plain XLSX in C# with Aspose.Cells | Aspose.Cells example for opening protected Excel and saving unprotected
// Tags: Aspose.Cells load encrypted XLSX | Aspose.Cells save unencrypted XLSX | Excel decryption preserving formulas C# | remove password from workbook Aspose.Cells | C# open protected Excel file

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDecrypt
{
    // The sample program accepts an encrypted XLSX file path, its password, and an output path, loads the workbook with LoadOptions using the supplied password, and then saves a new XLSX file without a password. All formulas, formatting, and other workbook content are retained.
    class Program
    {
        static void Main(string[] args)
        {
            string encryptedFilePath;
            string password;
            string outputFilePath;

            // Get parameters: either from command line or interactive input
            if (args.Length == 3)
            {
                encryptedFilePath = args[0];
                password = args[1];
                outputFilePath = args[2];
            }
            else
            {
                Console.WriteLine("Enter the path to the encrypted XLSX file:");
                encryptedFilePath = Console.ReadLine()?.Trim();

                Console.WriteLine("Enter the password for the encrypted file:");
                password = Console.ReadLine();

                Console.WriteLine("Enter the desired output path for the decrypted file:");
                outputFilePath = Console.ReadLine()?.Trim();
            }

            // Verify input file exists
            if (string.IsNullOrWhiteSpace(encryptedFilePath) || !File.Exists(encryptedFilePath))
            {
                Console.WriteLine($"Error: Encrypted file not found at '{encryptedFilePath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string? outputDir = Path.GetDirectoryName(outputFilePath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load options with password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                // Load the encrypted workbook
                Workbook workbook = new Workbook(encryptedFilePath, loadOptions);

                // Save without password (decrypted)
                workbook.Save(outputFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully decrypted and saved to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the decryption process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
