// Title: Determine if an Excel workbook is write‑protected and validate the password with Aspose.Cells for .NET
// Common Searches: how to check if an Excel file is write protected using Aspose.Cells in C# | validate workbook modification password with Aspose.Cells .NET API | C# program to test if a spreadsheet requires a password to edit | using Aspose.Cells to detect and verify write protection password in Excel workbook | automate password validation for protected Excel workbook with Aspose.Cells
// Tags: Aspose.Cells write protection validation | C# Excel workbook password check | Aspose.Cells workbook modification protection | detect write‑protected Excel file Aspose | validate Excel write protection password .NET

using System;
using Aspose.Cells;

namespace WorkbookPasswordCheck
{
    // Loads an Excel workbook with Aspose.Cells, reads its WriteProtection settings, determines if the workbook is write‑protected, validates a supplied password, outputs the result, and returns a boolean status via the process exit code.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookPasswordCheck <workbookPath> <password>");
                return;
            }

            string workbookPath = args[0];
            string passwordToTest = args[1];

            // Verify that the file exists
            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Access write‑protection settings
                WriteProtection writeProtection = workbook.Settings.WriteProtection;

                // Determine if the workbook is write‑protected
                bool isWriteProtected = writeProtection.IsWriteProtected;
                Console.WriteLine($"Workbook write‑protected: {isWriteProtected}");

                // If it is protected, validate the supplied password
                bool isPasswordValid = false;
                if (isWriteProtected)
                {
                    isPasswordValid = writeProtection.ValidatePassword(passwordToTest);
                    Console.WriteLine($"Password \"{passwordToTest}\" valid: {isPasswordValid}");
                }
                else
                {
                    Console.WriteLine("No password is required to modify this workbook.");
                }

                // Return the boolean result via exit code (0 = false, 1 = true) for automation scenarios
                // Here we consider "true" as the password being required and correct.
                int exitCode = (isWriteProtected && isPasswordValid) ? 1 : 0;
                Environment.Exit(exitCode);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                // Non‑zero exit code to indicate failure
                Environment.Exit(-1);
            }
        }
    }
}
