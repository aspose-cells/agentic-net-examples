// Title: C# console application to detect Excel workbook encryption and validate a password with Aspose.Cells
// Common Searches: how to determine if an Excel workbook is password protected using Aspose.Cells in C# | C# console program to test opening an encrypted Excel file with a supplied password via Aspose.Cells | using Aspose.Cells LoadOptions to open a password‑protected Excel workbook in .NET | check workbook encryption status without a password using Aspose.Cells Settings.IsEncrypted | verify whether an Excel file requires a password for modification with Aspose.Cells C#
// Tags: detect workbook encryption Aspose.Cells | load encrypted Excel file with LoadOptions password | check Settings.IsEncrypted property C# | console app Excel password verification Aspose.Cells | determine write‑protection of Excel workbook Aspose.Cells | validate supplied password for encrypted workbook .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionDetector
{
    // A C# console utility that receives an Excel file path (and optionally a password), attempts to load the workbook with Aspose.Cells without credentials, reports encryption status via the Settings.IsEncrypted flag or a password‑required exception, and if a password is provided, re‑loads the file using LoadOptions.Password to confirm whether the password unlocks the workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] - Full path to the workbook file.
        /// args[1] (optional) - Password to attempt opening an encrypted workbook.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookEncryptionDetector.exe <path-to-workbook> [password]");
                return;
            }

            string filePath = args[0];

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - \"{filePath}\"");
                return;
            }

            // First attempt: load without a password
            try
            {
                Workbook wb = new Workbook(filePath);
                // If loading succeeded, the workbook is not encrypted (or password not required)
                Console.WriteLine("Workbook loaded successfully.");
                Console.WriteLine($"IsEncrypted: {wb.Settings.IsEncrypted}");
                if (wb.Settings.IsEncrypted)
                {
                    // This case is rare because loading succeeded, but the flag may still be true for write‑protection.
                    Console.WriteLine("The workbook is encrypted for write‑protection (password required to modify).");
                }
                else
                {
                    Console.WriteLine("The workbook is NOT encrypted (no password required to open).");
                }
                return;
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws a generic exception when a password is required.
                // We'll inspect the message to confirm it's a password issue.
                if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("The workbook appears to be encrypted. A password is required to open it.");
                }
                else
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }

            // If a password argument was supplied, try to open with it and report the result.
            if (args.Length >= 2)
            {
                string suppliedPassword = args[1];
                try
                {
                    LoadOptions loadOptions = new LoadOptions { Password = suppliedPassword };
                    Workbook wbWithPassword = new Workbook(filePath, loadOptions);
                    Console.WriteLine("Workbook opened successfully with the supplied password.");
                    Console.WriteLine($"IsEncrypted after opening: {wbWithPassword.Settings.IsEncrypted}");
                    if (wbWithPassword.Settings.IsEncrypted)
                    {
                        Console.WriteLine("The workbook remains encrypted for write‑protection.");
                    }
                    else
                    {
                        Console.WriteLine("The workbook is fully decrypted (no further password required).");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to open workbook with the supplied password: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No password supplied. If you know the password, run the program again providing it as the second argument.");
            }
        }
    }
}
