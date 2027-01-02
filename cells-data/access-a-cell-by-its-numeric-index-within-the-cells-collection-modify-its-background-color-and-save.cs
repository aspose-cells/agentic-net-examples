using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsCellBackgroundDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (or load an existing one)
                // If you have an input file, replace the below line with:
                // Workbook workbook = new Workbook("input.xlsx");
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the numeric row and column indexes (zero‑based)
                // Example: row 2, column 3 corresponds to cell D3 in A1 notation
                int rowIndex = 2;      // third row (index starts at 0)
                int columnIndex = 3;   // fourth column

                // Access the cell by numeric index
                Cell targetCell = worksheet.Cells[rowIndex, columnIndex];

                // Put a sample value so the cell is not empty (optional)
                targetCell.PutValue("Colored Cell");

                // Retrieve the current style of the cell
                Style cellStyle = targetCell.GetStyle();

                // Set the background (foreground) color and pattern
                cellStyle.ForegroundColor = Color.Yellow;
                cellStyle.Pattern = BackgroundType.Solid;

                // Apply the modified style back to the cell
                targetCell.SetStyle(cellStyle);

                // Save the workbook to a file
                string outputPath = "CellBackgroundDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Cell at row {rowIndex} column {columnIndex} now has a yellow background.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}