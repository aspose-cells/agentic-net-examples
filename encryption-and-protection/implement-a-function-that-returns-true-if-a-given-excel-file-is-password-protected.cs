using System;
using System.IO;
using Aspose.Cells;

public static class ExcelProtectionHelper
{
    /// <param name="filePath">Full path to the Excel file.</param>
    /// <returns>True if the file requires a password; otherwise, false.</returns>
    public static bool IsExcelPasswordProtected(string filePath)
    {
        // Verify that the file exists to avoid FileNotFoundException.
        if (!File.Exists(filePath))
            throw new FileNotFoundException($"The file \"{filePath}\" was not found.", filePath);

        try
        {
            // Attempt to load the workbook without providing a password.
            // If the file is not protected, this will succeed.
            var workbook = new Workbook(filePath);
            return false; // Loaded successfully, so no password is required.
        }
        catch (CellsException ex)
        {
            // Aspose.Cells throws a CellsException when a password is required or incorrect.
            // Check the exception message for password‑related keywords.
            if (!string.IsNullOrEmpty(ex.Message) &&
                ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true; // The file is password protected.
            }

            // Re‑throw any other CellsException for the caller to handle.
            throw;
        }
        catch (Exception)
        {
            // Re‑throw unexpected exceptions (e.g., I/O errors) to the caller.
            throw;
        }
    }
}

// Simple entry point to satisfy the compiler.
public class Program
{
    public static void Main(string[] args)
    {
        // Example usage (uncomment and modify the path as needed):
        // string path = @"C:\Path\To\Your\File.xlsx";
        // bool protectedFile = ExcelProtectionHelper.IsExcelPasswordProtected(path);
        // Console.WriteLine($"Is password protected: {protectedFile}");
    }
}