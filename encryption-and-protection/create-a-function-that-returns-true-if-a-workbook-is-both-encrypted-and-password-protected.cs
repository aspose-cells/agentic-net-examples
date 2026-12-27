
// Title: C# method to check whether an Excel workbook is encrypted and password‑protected using Aspose.Cells
// Common Searches: Aspose.Cells C# check if Excel file requires a password | detect encrypted workbook using Aspose.Cells .NET | how to programmatically verify Excel workbook encryption in C# | load Excel file without password to test protection with Aspose.Cells | determine if workbook is password protected and encrypted via exception handling Aspose
// Tags: encrypted workbook identification Aspose.Cells | password‑protected Excel file verification .NET | CellsException handling for protected workbook | load workbook without password Aspose.Cells | verify workbook encryption C#

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionCheck
{
    // Provides a C# function that attempts to open an Excel file with Aspose.Cells without a password; if a CellsException containing password‑related text is thrown, the workbook is identified as both encrypted and password‑protected.
    class Program
    {
        /// <param name="filePath">Full path to the workbook file.</param>
        /// <returns>True if the workbook is encrypted and password‑protected; otherwise false.</returns>
        static bool IsWorkbookEncryptedAndPasswordProtected(string filePath)
        {
            // Verify that the file exists to avoid FileNotFoundException.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                return false;
            }

            try
            {
                // Attempt to load the workbook without providing a password.
                // If the file is not protected this will succeed.
                var wb = new Workbook(filePath);
                // Loaded successfully → not password protected.
                return false;
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws CellsException when a password is required.
                // Check the exception message for password‑related text.
                if (ex.Message != null &&
                    ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // The file requires a password, which means it is encrypted and password protected.
                    return true;
                }

                Console.WriteLine($"CellsException while loading workbook: {ex.Message}");
                return false;
            }
            catch (Exception ex)
            {
                // Any other unexpected exception.
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return false;
            }
        }

        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookProtectionCheck <path-to-workbook>");
                return;
            }

            string filePath = args[0];

            try
            {
                bool result = IsWorkbookEncryptedAndPasswordProtected(filePath);
                Console.WriteLine($"Workbook \"{filePath}\" encrypted & password protected: {result}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}
