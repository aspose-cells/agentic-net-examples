using System;
using System.IO;
using Aspose.Cells;

public static class WorkbookHelper
{
    /// <param name="inputPath">Path to the source workbook file.</param>
    /// <param name="outputPath">Path where the recalculated workbook will be saved.</param>
    public static void Recalculate(string inputPath, string outputPath)
    {
        try
        {
            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input workbook not found: {inputPath}");

            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Perform a full recalculation of all formulas.
            workbook.CalculateFormula();

            // Ensure the output directory exists.
            string outDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                Directory.CreateDirectory(outDir);

            // Save the workbook with the newly calculated values.
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            // Log or rethrow as needed; here we simply write to console.
            Console.Error.WriteLine($"Error during recalculation: {ex.Message}");
            throw;
        }
    }
}

public class Program
{
    // Entry point required for a console application.
    public static void Main(string[] args)
    {
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: <inputWorkbookPath> <outputWorkbookPath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        try
        {
            WorkbookHelper.Recalculate(inputPath, outputPath);
            Console.WriteLine($"Workbook recalculated and saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to recalculate workbook: {ex.Message}");
        }
    }
}