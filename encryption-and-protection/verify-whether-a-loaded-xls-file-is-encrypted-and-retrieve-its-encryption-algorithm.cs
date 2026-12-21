// Title: Determine if an XLS workbook is encrypted and retrieve its encryption algorithm with Aspose.Cells for .NET (C#)
// Common Searches: how to check if an XLS file is password protected using Aspose.Cells in C# | C# code to detect encryption on an Excel .xls workbook with Aspose.Cells | retrieve encryption algorithm of a protected XLS file without password using Aspose.Cells | Aspose.Cells load options to test XLS encryption status in .NET | identify if an Excel .xls workbook is encrypted and get algorithm via Aspose.Cells API
// Tags: XLS encryption detection Aspose.Cells | Aspose.Cells get workbook encryption algorithm C# | load encrypted Excel file without password Aspose.Cells | handle password‑protected XLS workbook .NET | determine workbook encryption status Aspose.Cells | exception handling for encrypted Excel files C#

using System;
using System.IO;
using Aspose.Cells;

namespace VerifyXlsEncryption
{
    // The example validates a single file‑path argument, confirms the file exists, and attempts to load the XLS workbook with Aspose.Cells using default LoadOptions. Successful loading indicates the file is not encrypted. If an exception occurs, the code checks the message for a password‑related hint; when found, it reports the workbook as encrypted and notes that the specific encryption algorithm cannot be identified without the password. Other exceptions are reported as unexpected errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: VerifyXlsEncryption.exe <path-to-xls-file>");
                return;
            }

            string filePath = args[0];

            // Ensure the file exists before attempting to load it
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - \"{filePath}\"");
                return;
            }

            try
            {
                // Attempt to load the workbook without a password.
                // If the file is encrypted, Aspose.Cells will throw an exception.
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(filePath, loadOptions);

                // If loading succeeds, the file is not encrypted.
                Console.WriteLine($"File: {Path.GetFileName(filePath)}");
                Console.WriteLine("Is Encrypted: False");
                Console.WriteLine("The file is not encrypted.");
            }
            catch (Exception ex)
            {
                // Determine if the exception is due to password protection.
                // Aspose.Cells throws a generic exception with a message indicating the need for a password.
                string message = ex.Message ?? string.Empty;
                bool isPasswordError = message.IndexOf("Password", StringComparison.OrdinalIgnoreCase) >= 0;

                Console.WriteLine($"File: {Path.GetFileName(filePath)}");

                if (isPasswordError)
                {
                    Console.WriteLine("Is Encrypted: True");
                    Console.WriteLine("Encryption Algorithm: Unable to determine without password (file is password‑protected).");
                }
                else
                {
                    Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                }
            }
        }
    }
}
