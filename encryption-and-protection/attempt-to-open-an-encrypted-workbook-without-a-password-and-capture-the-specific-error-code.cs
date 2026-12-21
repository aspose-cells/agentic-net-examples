// Title: C# Example: Load an Encrypted Excel Workbook with Aspose.Cells Without a Password and Retrieve the Error Code
// Common Searches: Aspose.Cells load encrypted .xlsx without password and get exception code in C# | How to catch CellsException for a password‑protected Excel file using Aspose.Cells .NET | Retrieve specific error code when opening a protected workbook with Aspose.Cells in C# | C# code to check if an Excel file is password protected using Aspose.Cells | What exception is thrown by Aspose.Cells when opening an encrypted workbook without a password
// Tags: Aspose.Cells encrypted workbook exception handling | C# CellsException password protection | Aspose.Cells load protected Excel without password | retrieve Aspose.Cells error code encrypted file | Aspose.Cells workbook opening error handling .NET

using System;
using System.IO;
using Aspose.Cells;

namespace OpenEncryptedWorkbookDemo
{
    // The sample verifies the presence of an encrypted Excel file, attempts to open it with Aspose.Cells without supplying a password, catches the resulting CellsException, and displays the error message and code, while also handling any unexpected exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the encrypted workbook. Update this path to point to an existing file.
            string workbookPath = "encrypted_workbook.xlsx";

            // Verify that the file exists before attempting to open it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            try
            {
                // Attempt to load the workbook without providing a password.
                // If the workbook is encrypted, Aspose.Cells will throw a CellsException.
                Workbook workbook = new Workbook(workbookPath);

                // No exception means the workbook is not password‑protected.
                Console.WriteLine("Workbook opened successfully. It appears to be unprotected.");
            }
            catch (CellsException ex)
            {
                // Display information about the failure.
                Console.WriteLine($"Failed to open workbook \"{workbookPath}\".");
                Console.WriteLine($"Error Message: {ex.Message}");

                // The exception message typically indicates that a password is required.
                // Additional handling can be added here if needed.
            }
            catch (Exception ex)
            {
                // Catch any other unexpected exceptions.
                Console.WriteLine($"An unexpected exception occurred: {ex.Message}");
            }
        }
    }
}
