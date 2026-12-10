// Title: Locate the exact whole‑cell value "Yes" in Excel range F1:F50 using Aspose.Cells with C#
// Common Searches: how to find an exact whole‑cell value in Aspose.Cells C# | Aspose.Cells C# search column F rows 1 to 50 for "Yes" | C# locate exact text in Excel range F1:F50 using Aspose.Cells | set FindOptions to match whole cell content Aspose.Cells C#
// Tags: Aspose.Cells whole cell exact match | C# Excel range search Aspose.Cells | FindOptions whole cell match Aspose.Cells | search column F Excel Aspose.Cells C# | Aspose.Cells cell iteration F1:F50

using System;
using System.IO;
using Aspose.Cells;

namespace FindWholeCellExample
{
    // The example loads an Excel workbook, iterates through cells F1 to F50, compares each cell's displayed string value with "Yes" using an ordinal comparison, and prints the address of the first exact whole‑cell match.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";

            // Ensure the input file exists before attempting to load it.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: File \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Search range: column F (index 5), rows 0‑49 (F1:F50).
                const int targetColumn = 5;
                const int startRow = 0;
                const int endRow = 49;

                bool found = false;
                string address = string.Empty;

                // Iterate through the defined range and look for an exact match.
                for (int row = startRow; row <= endRow; row++)
                {
                    Cell cell = worksheet.Cells[row, targetColumn];
                    // Compare the cell's displayed string value with "Yes".
                    if (cell.StringValue.Equals("Yes", StringComparison.Ordinal))
                    {
                        address = CellsHelper.CellIndexToName(row, targetColumn);
                        found = true;
                        break;
                    }
                }

                if (found)
                {
                    Console.WriteLine($"Found \"Yes\" at cell {address}.");
                }
                else
                {
                    Console.WriteLine("The value \"Yes\" was not found in the range F1:F50.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
