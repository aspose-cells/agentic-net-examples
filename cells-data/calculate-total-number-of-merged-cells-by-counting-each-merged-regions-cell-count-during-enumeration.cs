using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        // Load the workbook (use the provided load rule)
        // {LoadWorkbook}
        Workbook workbook = new Workbook("input.xlsx");

        int totalMergedCells = 0;

        // Iterate through each worksheet
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Enumerate merged regions in the worksheet
            foreach (CellArea area in sheet.Cells.MergedCells)
            {
                // Calculate the number of cells in the current merged region
                int rows = area.EndRow - area.StartRow + 1;
                int cols = area.EndColumn - area.StartColumn + 1;
                totalMergedCells += rows * cols;
            }
        }

        Console.WriteLine("Total merged cells count: " + totalMergedCells);

        // Save the workbook if needed (use the provided save rule)
        // {SaveWorkbook}
        workbook.Save("output.xlsx");
    }
}