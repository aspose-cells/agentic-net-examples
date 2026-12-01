// Title: Detect whether an Excel workbook is encrypted using Aspose.Cells LoadOptions in C#
// Common Searches: C# Aspose.Cells how to determine if an .xlsx file is password protected | Check encryption flag of Excel workbook with Aspose.Cells LoadOptions | Read Workbook.Settings.IsEncrypted property in Aspose.Cells example | Load Excel file without password and detect encryption using Aspose.Cells | Prompt for password after detecting encrypted workbook with Aspose.Cells
// Tags: Aspose.Cells LoadOptions encryption flag | Workbook.Settings.IsEncrypted usage | C# check Excel file password protection | reload workbook with password Aspose.Cells | handle CellsException incorrect password

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionCheck
{
    // This C# console program accepts a file path, verifies the file exists, loads the workbook with default LoadOptions, reads Workbook.Settings.IsEncrypted to report if the Excel file is encrypted, and if it is, prompts for a password and reloads the workbook using LoadOptions.Password. It includes specific handling for Aspose.Cells CellsException and general exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: WorkbookEncryptionCheck <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Verify that the file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook with default options (no password supplied)
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Check the encryption flag via WorkbookSettings
                bool isEncrypted = workbook.Settings.IsEncrypted;

                Console.WriteLine($"File: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Encrypted: {isEncrypted}");

                if (isEncrypted)
                {
                    // Prompt for password to open the encrypted workbook
                    Console.Write("The workbook is encrypted. Enter password to open it (or press Enter to skip): ");
                    string password = Console.ReadLine();

                    if (!string.IsNullOrEmpty(password))
                    {
                        // Reload the workbook with the supplied password
                        LoadOptions pwdOptions = new LoadOptions { Password = password };
                        Workbook unlockedWorkbook = new Workbook(workbookPath, pwdOptions);
                        Console.WriteLine("Password accepted. Workbook loaded successfully.");
                        // Additional processing can be done here...
                    }
                    else
                    {
                        Console.WriteLine("No password supplied. Workbook remains locked.");
                    }
                }
                else
                {
                    Console.WriteLine("The workbook is not encrypted and can be used directly.");
                    // Additional processing can be done here...
                }
            }
            catch (CellsException cex)
            {
                // Handles errors specific to Aspose.Cells, such as incorrect password
                Console.WriteLine($"Aspose.Cells error: {cex.Message}");
            }
            catch (Exception ex)
            {
                // General exception handling
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
