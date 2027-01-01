// Title: C# example to locate cells with numeric values greater than 1000 and retrieve their A1 addresses using Aspose.Cells
// Common Searches: Aspose.Cells C# find cells where value > 1000 and get cell address | how to list Excel cell addresses for numbers above 1000 with Aspose.Cells .NET | retrieve A1 notation of cells containing values exceeding 1000 using Aspose.Cells | C# iterate all worksheets and collect addresses of large numeric values in a workbook | filter numeric cells greater than 1000 in an Excel file with Aspose.Cells API
// Tags: filter numeric cells >1000 Aspose.Cells | extract A1 cell addresses C# | iterate worksheets Aspose.Cells .NET | numeric threshold search Excel Aspose | collect large number cell locations Aspose.Cells | C# workbook cell value comparison Aspose

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace FindNumericValuesGreaterThanThousand
{
    // The program loads an Excel workbook with Aspose.Cells, walks through every worksheet and cell, checks for numeric values, records the A1‑style addresses of cells whose numeric value exceeds 1000, and prints the collected addresses.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: FindNumericValuesGreaterThanThousand <input_excel_file_path>");
                return;
            }

            string inputFilePath = args[0];

            // Verify that the file exists
            if (!System.IO.File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: The file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFilePath);

                // List to hold addresses of cells that meet the criteria
                List<string> matchingAddresses = new List<string>();

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Access the cells collection of the current worksheet
                    Cells cells = worksheet.Cells;

                    // Iterate through each cell in the worksheet
                    foreach (Cell cell in cells)
                    {
                        // Check if the cell contains a numeric value
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double numericValue = cell.DoubleValue;

                            // Collect the address if the value is greater than 1000
                            if (numericValue > 1000)
                            {
                                // cell.Name returns the address in A1 notation
                                matchingAddresses.Add($"{worksheet.Name}!{cell.Name}");
                            }
                        }
                    }
                }

                // Output the results
                if (matchingAddresses.Count == 0)
                {
                    Console.WriteLine("No numeric values greater than 1000 were found in the workbook.");
                }
                else
                {
                    Console.WriteLine("Cells with numeric values greater than 1000:");
                    foreach (string address in matchingAddresses)
                    {
                        Console.WriteLine(address);
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
