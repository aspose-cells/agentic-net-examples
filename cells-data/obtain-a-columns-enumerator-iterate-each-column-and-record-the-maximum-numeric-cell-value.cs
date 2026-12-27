using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Obtain the Columns collection for the worksheet
            var columns = sheet.Cells.Columns;

            double maxValue = double.MinValue;

            // Determine the last row that contains data
            int maxRow = sheet.Cells.MaxDataRow;
            if (maxRow < 0) maxRow = 0; // handle empty sheet

            // Iterate each column in the worksheet
            for (int colIndex = 0; colIndex < columns.Count; colIndex++)
            {
                // Iterate each cell within the current column by row index
                for (int rowIndex = 0; rowIndex <= maxRow; rowIndex++)
                {
                    Cell cell = sheet.Cells[rowIndex, colIndex];
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double val = cell.DoubleValue;
                        if (val > maxValue)
                        {
                            maxValue = val;
                        }
                    }
                }
            }

            // Output the maximum numeric value found
            Console.WriteLine("Maximum numeric value: " + maxValue);

            // Optionally write the result back to the worksheet and save
            sheet.Cells["A1"].PutValue(maxValue);
            workbook.Save(outputPath);
            Console.WriteLine($"Result saved to {outputPath}");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors gracefully
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}