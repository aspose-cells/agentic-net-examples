// Title: Protect every worksheet in an Excel workbook with a single password using Aspose.Cells for .NET while preserving formatting
// Common Searches: C# Aspose.Cells protect all worksheets with same password and keep formatting | How to apply worksheet protection to every sheet in a .xlsx using Aspose.Cells .NET | Bulk protect Excel worksheets programmatically without losing cell styles Aspose.Cells | Set password protection on each worksheet in a workbook using Aspose.Cells for .NET | Iterate worksheets and apply ProtectionType.All in Aspose.Cells C# example
// Tags: Aspose.Cells worksheet bulk protection | C# protect all sheets with password | Aspose.Cells preserve formatting on sheet protection | ProtectionType.All usage Aspose.Cells | Excel workbook password protection .NET

using System;
using Aspose.Cells;

// The example loads an Excel workbook, iterates through all worksheets, applies full protection with a specified password using ProtectionType.All, and saves the file, ensuring that all existing formatting and styles remain unchanged.
class Program
{
    /// <param name="args">
    /// args[0] - Path to the input Excel file (required)
    /// args[1] - Path to the output Excel file (required)
    /// args[2] - Password to apply to each worksheet (optional, default = "Password123")
    /// </param>
    static void Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx> [password]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];
        string password = args.Length >= 3 ? args[2] : "Password123";

        try
        {
            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets and protect each one.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Protect with all protection types using the supplied password.
                // The third parameter (oldPassword) is null because the sheet is not yet protected.
                sheet.Protect(ProtectionType.All, password, null);
            }

            // Save the modified workbook to the output path.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully saved protected workbook to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
