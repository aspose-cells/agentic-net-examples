using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load the workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Get the target cell (e.g., A1)
        Cell cell = worksheet.Cells["A1"];

        // Read the QuotePrefix style property
        bool quotePrefix = cell.GetStyle().QuotePrefix;

        // Log the value
        Console.WriteLine($"QuotePrefix for cell {cell.Name}: {quotePrefix}");
    }
}