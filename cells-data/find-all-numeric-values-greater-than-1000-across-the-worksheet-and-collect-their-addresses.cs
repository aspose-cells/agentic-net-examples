using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input Excel file path.
        string inputPath;
        if (args.Length > 0)
        {
            inputPath = args[0];
        }
        else
        {
            // Default file name; ensure this file exists in the working directory.
            inputPath = "input.xlsx";
        }

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // List to hold addresses of cells meeting the criteria.
            List<string> matchingAddresses = new List<string>();

            // Iterate through each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Use MaxDataRow/MaxDataColumn to limit the scan to used range.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null)
                            continue;

                        // Check if the cell contains a numeric value.
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double numericValue = cell.DoubleValue;
                            if (numericValue > 1000)
                            {
                                // Include worksheet name for clarity.
                                string address = $"{sheet.Name}!{cell.Name}";
                                matchingAddresses.Add(address);
                            }
                        }
                    }
                }
            }

            // Output results.
            Console.WriteLine("Cells with numeric values greater than 1000:");
            foreach (string addr in matchingAddresses)
            {
                Console.WriteLine(addr);
            }
            Console.WriteLine($"Total cells found: {matchingAddresses.Count}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}