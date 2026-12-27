// Title: Check if an Excel workbook is protected with an open password or a modify password using Aspose.Cells for .NET
// Common Searches: how to determine if an Excel file is password‑protected for opening with Aspose.Cells in C# | Aspose.Cells C# detect write‑protection status of a workbook | C# code to read Workbook.IsWorkbookProtectedWithPassword and write protection flag | identify whether an Excel workbook requires a password to modify using Aspose.Cells | handle password‑protected Excel files when loading with Aspose.Cells .NET
// Tags: Workbook.IsWorkbookProtectedWithPassword example | Workbook.Settings.WriteProtection.IsWriteProtected example | detect Excel open password Aspose.Cells | detect Excel modify password Aspose.Cells | Aspose.Cells password protection detection .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook with Aspose.Cells, then uses Workbook.IsWorkbookProtectedWithPassword and Workbook.Settings.WriteProtection.IsWriteProtected to report whether the file requires a password to open or to modify, and includes error handling for password‑protected or missing files.
class Program
{
    static void Main(string[] args)
    {
        // Determine workbook path (command‑line argument or default)
        string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

        Console.WriteLine($"Analyzing workbook: {workbookPath}");

        // Verify that the file exists before attempting to load it
        if (!File.Exists(workbookPath))
        {
            Console.WriteLine("Error: The specified workbook file was not found.");
            return;
        }

        try
        {
            // Load the workbook (no password supplied)
            Workbook workbook = new Workbook(workbookPath);

            // Does the workbook require a password to open?
            bool requiresOpenPassword = workbook.IsWorkbookProtectedWithPassword;

            // Does the workbook require a password to modify?
            bool requiresModifyPassword = workbook.Settings.WriteProtection.IsWriteProtected;

            Console.WriteLine("Password requirements:");
            Console.WriteLine($"  - Requires password to open:    {requiresOpenPassword}");
            Console.WriteLine($"  - Requires password to modify: {requiresModifyPassword}");
        }
        catch (CellsException ex)
        {
            // Thrown when the file is password‑protected for opening
            Console.WriteLine("The workbook cannot be opened without a password. It requires a password to open.");
            Console.WriteLine($"Error details: {ex.Message}");
        }
        catch (Exception ex)
        {
            // Any other unexpected errors
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }
}
