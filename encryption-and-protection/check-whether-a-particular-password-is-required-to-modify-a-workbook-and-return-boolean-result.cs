// Title: Check if an Excel workbook is write‑protected and verify its modification password using Aspose.Cells in C#
// Common Searches: how to determine if an Excel workbook is write protected with Aspose.Cells in C# | Aspose.Cells C# code to validate the edit password of a workbook | detect write protection on an Excel file and test the password programmatically | verify whether an Excel file requires a password for editing using Aspose.Cells .NET | C# example for checking workbook modification password with Aspose.Cells
// Tags: Aspose.Cells write protection validation C# | Workbook.Settings.WriteProtection API usage | Excel edit password verification Aspose.Cells | C# detect write‑protected workbook | Aspose.Cells password validation for modification

using System;
using Aspose.Cells;

// The sample loads an Excel workbook with Aspose.Cells, reads its WriteProtection settings to see if the file is write‑protected, and then uses WriteProtection.ValidatePassword to test a supplied password, returning a boolean indicating whether the password allows modifications.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program <excelFilePath> <passwordToTest>");
            return;
        }

        string filePath = args[0];
        string passwordToTest = args[1];

        try
        {
            // Load the workbook from the supplied file path.
            // This will throw if the file does not exist or is not a valid Excel format.
            Workbook workbook = new Workbook(filePath);

            // Access the write‑protection settings of the workbook.
            WriteProtection writeProtection = workbook.Settings.WriteProtection;

            // Determine whether the workbook is currently write‑protected.
            bool isWriteProtected = writeProtection.IsWriteProtected;
            Console.WriteLine($"Workbook write‑protected: {isWriteProtected}");

            // If the workbook is not protected, there is no password to validate.
            if (!isWriteProtected)
            {
                Console.WriteLine("The workbook is not protected with a password. No validation needed.");
                return;
            }

            // Validate the supplied password against the write‑protection password.
            // ValidatePassword returns true only when the passwords match.
            bool isPasswordValid = writeProtection.ValidatePassword(passwordToTest);
            Console.WriteLine($"Password '{passwordToTest}' is {(isPasswordValid ? "valid" : "invalid")} for modifying the workbook.");

            // Optionally, you could return the boolean as an exit code:
            // Environment.Exit(isPasswordValid ? 0 : 1);
        }
        catch (Exception ex)
        {
            // Any exception (file not found, corrupted file, etc.) is reported to the user.
            Console.WriteLine($"Error processing workbook: {ex.Message}");
        }
    }
}
