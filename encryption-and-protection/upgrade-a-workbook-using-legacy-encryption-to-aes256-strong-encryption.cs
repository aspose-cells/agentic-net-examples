using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        // Path to the workbook encrypted with legacy (weak) encryption
        string inputPath = "legacy_encrypted.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        // Password used for the legacy encrypted file
        string legacyPassword = "oldPassword";

        try
        {
            // Load the workbook using LoadOptions with the legacy password
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = legacyPassword
            };
            Workbook workbook = new Workbook(inputPath, loadOptions);

            // Set a new password for the upgraded file (default encryption will be applied)
            workbook.Settings.Password = "newStrongPassword";

            // Save the workbook with the upgraded encryption
            string outputPath = "upgraded_encrypted.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with upgraded encryption to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Handle any errors that occur during loading or saving
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}