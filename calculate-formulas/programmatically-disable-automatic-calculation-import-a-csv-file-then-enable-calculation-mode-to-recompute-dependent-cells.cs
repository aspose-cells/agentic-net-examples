using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the CSV file
            string csvPath = "input.csv";

            // Ensure the CSV file exists before attempting to load it
            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Input file not found: {csvPath}");
                return;
            }

            // Load CSV file into a workbook using appropriate LoadOptions
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
            Workbook workbook = new Workbook(csvPath, loadOptions);

            // Recalculate all formulas in the workbook (if any)
            workbook.CalculateFormula();

            // Save the workbook as XLSX
            string outputPath = "output.xlsx";

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}