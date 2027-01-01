// Title: Detect encrypted Excel workbook and display a warning using Aspose.Cells for .NET (C#)
// Common Searches: how to determine if an Excel file is password protected with Aspose.Cells in C# | C# Aspose.Cells check if a workbook is encrypted before opening | using Workbook.Settings.IsEncrypted to identify encrypted Excel files | handle CellsException when opening a password‑protected workbook with Aspose.Cells | display warning for encrypted Excel workbook using Aspose.Cells .NET
// Tags: Aspose.Cells detect workbook encryption | Workbook.Settings.IsEncrypted usage | LoadOptions password property Aspose.Cells | C# handle CellsException encrypted Excel | check Excel file password protection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionCheck
{
    // The example loads an Excel workbook with Aspose.Cells, optionally supplies a password via LoadOptions, checks the Workbook.Settings.IsEncrypted flag, prints a warning if the file is encrypted, and catches CellsException to handle missing or incorrect passwords.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No workbook file path supplied.");
                Console.WriteLine("Usage: WorkbookEncryptionCheck.exe <path-to-workbook> [password]");
                return;
            }

            string filePath = args[0];
            string password = args.Length > 1 ? args[1] : null;

            // Ensure the file exists before attempting to load it.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Prepare load options – set password only when it is provided.
                LoadOptions loadOptions = new LoadOptions();
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(filePath, loadOptions);

                // Determine encryption status.
                bool isEncrypted = workbook.Settings.IsEncrypted;

                if (isEncrypted)
                {
                    Console.WriteLine($"Warning: The workbook \"{filePath}\" is encrypted and requires a password to open.");
                }
                else
                {
                    Console.WriteLine($"The workbook \"{filePath}\" is not encrypted.");
                }
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws CellsException when a password is required or incorrect.
                if (ex.Message != null && ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine($"Warning: The workbook \"{filePath}\" is encrypted. A valid password is required to open it.");
                }
                else
                {
                    Console.WriteLine($"Error loading workbook \"{filePath}\": {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Handle any other unexpected errors.
                Console.WriteLine($"Error loading workbook \"{filePath}\": {ex.Message}");
            }
        }
    }
}
