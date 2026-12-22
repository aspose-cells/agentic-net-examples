using System;
using Aspose.Cells;

class MergedCellProcessor
{
    static void Main()
    {
        // {LoadWorkbook}
        // Load an existing workbook (replace with your file path)
        var workbook = new Workbook("input.xlsx");

        // Get the first worksheet (adjust index as needed)
        var worksheet = workbook.Worksheets[0];

        // Enumerate all cells in the used range
        for (int row = worksheet.Cells.MinRow; row <= worksheet.Cells.MaxRow; row++)
        {
            for (int col = worksheet.Cells.MinColumn; col <= worksheet.Cells.MaxColumn; col++)
            {
                var cell = worksheet.Cells[row, col];

                // Check if the cell belongs to a merged range
                if (cell.IsMerged)
                {
                    // Process the merged cell (example: output its address and value)
                    Console.WriteLine($"Merged cell at {cell.Name} with value: {cell.Value}");
                }
            }
        }

        // {SaveWorkbook}
        // Save the workbook after processing (optional)
        workbook.Save("output.xlsx");
    }
}