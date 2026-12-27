using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the output file path first to exclude it from the input list.
        string outputFile = Path.Combine(Directory.GetCurrentDirectory(), "MergedWorkbook.xlsx");

        // Get all .xlsx files in the current directory, excluding the output file if it already exists.
        string[] allFiles = Directory.GetFiles(Directory.GetCurrentDirectory(), "*.xlsx");
        string[] inputFiles = Array.FindAll(allFiles, f => !string.Equals(Path.GetFullPath(f), Path.GetFullPath(outputFile), StringComparison.OrdinalIgnoreCase));

        if (inputFiles.Length == 0)
        {
            Console.WriteLine("No .xlsx files found to merge.");
            return;
        }

        // Create a new workbook that will hold the merged result.
        Workbook mergedWorkbook = new Workbook();
        mergedWorkbook.Worksheets.Clear(); // Remove the default empty worksheet.

        foreach (string filePath in inputFiles)
        {
            try
            {
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: {filePath}");
                    continue;
                }

                Console.WriteLine($"Loading workbook: {Path.GetFileName(filePath)}");
                Workbook sourceWorkbook = new Workbook(filePath);

                // Copy each worksheet from the source workbook into the merged workbook.
                foreach (Worksheet sourceSheet in sourceWorkbook.Worksheets)
                {
                    // Add a copy of the source worksheet by name.
                    mergedWorkbook.Worksheets.AddCopy(sourceSheet.Name);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
            }
        }

        // Ensure there is at least one worksheet in the result.
        if (mergedWorkbook.Worksheets.Count == 0)
        {
            mergedWorkbook.Worksheets.Add("Sheet1");
        }

        try
        {
            mergedWorkbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Merged workbook saved successfully to: {outputFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save merged workbook: {ex.Message}");
        }
    }
}