// Title: How to detect if an Excel workbook is encrypted using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells load Excel file and determine if it is password protected | Check .xlsx encryption status with Aspose.Cells without supplying a password | Identify encrypted workbook in .NET by catching CellsException | Retrieve Workbook.Settings.IsEncrypted value using Aspose.Cells in C# | Determine if an Excel file requires a password before opening with Aspose.Cells
// Tags: Aspose.Cells identify password-protected workbook | Workbook.Settings.IsEncrypted property usage C# | catch CellsException for encrypted Excel file | load Excel file without password Aspose.Cells | .NET check .xlsx encryption status

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionCheck
{
    // The example loads an Excel workbook with Aspose.Cells using default LoadOptions, then reads the Workbook.Settings.IsEncrypted flag to report encryption. If the file is password‑protected, Aspose.Cells throws a CellsException, which is caught and interpreted as an encrypted workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook without providing a password.
                // If the file is encrypted, Aspose.Cells will throw a CellsException.
                LoadOptions loadOptions = new LoadOptions();
                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Use WorkbookSettings to check encryption status.
                bool isEncrypted = workbook.Settings.IsEncrypted;

                Console.WriteLine("Workbook loaded successfully.");
                Console.WriteLine($"IsEncrypted: {isEncrypted}");
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws a CellsException when a password is required.
                // Check the message for password-related information.
                if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("The workbook is encrypted and requires a password to open.");
                }
                else
                {
                    Console.WriteLine($"An error occurred while loading the workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
