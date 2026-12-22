using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";
        const string oldPassword = "oldPassword";
        const string newPassword = "newPassword";

        try
        {
            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            // Load the existing workbook
            var workbook = new Workbook(inputPath);

            // Unprotect the workbook (structure) using the current password
            workbook.Unprotect(oldPassword);

            // Add a new worksheet and hide it
            var hiddenSheet = workbook.Worksheets.Add("HiddenSheet");
            hiddenSheet.IsVisible = false; // Makes the sheet hidden

            // Protect only the workbook structure with a new password
            workbook.Protect(ProtectionType.Structure, newPassword);

            // Ensure the output directory exists
            var outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}