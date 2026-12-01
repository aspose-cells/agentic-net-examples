// Title: Detect encrypted Excel workbook with Aspose.Cells for .NET and display a warning
// Common Searches: asp.net c# check if an Excel file is password protected using Aspose.Cells | how to use Workbook.Settings.IsEncrypted to identify encrypted workbooks in C# | catch CellsException for missing password when loading Excel with Aspose.Cells | show console warning when opening a password‑protected workbook with Aspose.Cells | determine encryption status of a .xlsx file without supplying a password in Aspose.Cells
// Tags: Aspose.Cells workbook encryption detection | C# Workbook.Settings.IsEncrypted usage | CellsException invalid password handling | console alert for encrypted workbook | load encrypted .xlsx using Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookEncryptionCheck
{
    // The example loads an Excel file with Aspose.Cells, reads the Workbook.Settings.IsEncrypted flag to determine if the workbook is password‑protected, and prints a warning when encryption is detected. It also catches a CellsException for missing or incorrect passwords and reports the issue to the console.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            // If a path is supplied as a command‑line argument it is used,
            // otherwise a default file name is assumed (adjust as needed).
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            Console.WriteLine($"Attempting to load workbook: {workbookPath}");

            try
            {
                // Load the workbook without providing a password.
                // If the file is encrypted and no password is supplied,
                // Aspose.Cells will throw a CellsException.
                Workbook workbook = new Workbook(workbookPath);

                // At this point the workbook has been opened successfully.
                // The IsEncrypted property tells us whether the workbook
                // was protected with a password (even though we could open it,
                // e.g., it might have been opened with a default empty password).
                bool isEncrypted = workbook.Settings.IsEncrypted;

                Console.WriteLine($"Workbook loaded successfully.");
                Console.WriteLine($"IsEncrypted: {isEncrypted}");

                if (isEncrypted)
                {
                    Console.WriteLine("Warning: The workbook is encrypted (password protected).");
                }
                else
                {
                    Console.WriteLine("The workbook is not encrypted.");
                }
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws a CellsException when the file is password‑protected
                // and no (or an incorrect) password is supplied.
                // The exact error code for a missing password is 1001 (Invalid password).
                // Since error codes may vary between versions, we also inspect the message.
                if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    Console.WriteLine("Warning: The workbook is encrypted and requires a password to open.");
                }
                else
                {
                    Console.WriteLine($"Error loading workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Catch any other unexpected exceptions.
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
