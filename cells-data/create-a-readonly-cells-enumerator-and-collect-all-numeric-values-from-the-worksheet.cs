using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file '{inputPath}' was not found.");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // List to store all numeric values found in the worksheet
        List<double> numericValues = new List<double>();

        try
        {
            // Enumerate through all cells in the worksheet
            foreach (Cell cell in worksheet.Cells)
            {
                // Check if the cell contains a numeric value
                if (cell.Type == CellValueType.IsNumeric)
                {
                    numericValues.Add(cell.DoubleValue);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during cell enumeration: {ex.Message}");
            return;
        }

        // Output the collected numeric values
        foreach (double value in numericValues)
        {
            Console.WriteLine(value);
        }
    }
}