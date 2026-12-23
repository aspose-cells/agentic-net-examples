using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.ods";
            const string outputPath = "output.ods";

            // Verify that the input file exists before loading
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the existing ODS workbook
            Workbook workbook = new Workbook(inputPath);

            // Configure ODS save options (use the non‑obsolete SaveFormat)
            OdsSaveOptions saveOptions = new OdsSaveOptions(SaveFormat.Ods);

            // If the used Aspose.Cells version supports OdfStrictVersion, it can be set here.
            // Example (uncomment when available):
            // saveOptions.OdfStrictVersion = OdfStrictVersion.Version_1_1;

            // Save the workbook
            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}