using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

class Program
{
    static async Task Main(string[] args)
    {
        // Input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output_frozen.xlsx";

        // Ensure there is a workbook to load. If the input file does not exist, create a simple one.
        if (!File.Exists(inputPath))
        {
            CreateSampleWorkbook(inputPath);
            Console.WriteLine($"Sample workbook created at '{inputPath}'.");
        }

        try
        {
            // Load the workbook asynchronously using Task.Run to avoid blocking the main thread.
            Workbook workbook = await Task.Run(() => new Workbook(inputPath));
            Console.WriteLine($"Workbook '{inputPath}' loaded successfully.");

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Apply FreezePanes.
            // Freeze at cell C3 (row index 2, column index 2) with 3 frozen rows and 3 frozen columns.
            // Using the overload that takes row, column, freezedRows, freezedColumns.
            worksheet.FreezePanes(2, 2, 3, 3);
            Console.WriteLine("FreezePanes applied: row 2, column 2, 3 frozen rows, 3 frozen columns.");

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Helper method to create a simple workbook with some data.
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Populate a few rows and columns with sample data.
        for (int row = 0; row < 10; row++)
        {
            for (int col = 0; col < 5; col++)
            {
                ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
            }
        }

        wb.Save(path, SaveFormat.Xlsx);
    }
}