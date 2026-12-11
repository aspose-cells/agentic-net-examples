// Title: Search for cells with wildcard pattern *2023* in column L (L1:L100) using Aspose.Cells FindOptions in C#
// Common Searches: how to use wildcards with FindOptions to search a specific Excel column in C# | Aspose.Cells find cells containing 2023 in column L between rows 1 and 100 | limit FindOptions search to range L1:L100 in a .xlsx workbook using C# | C# example of LookAtType.Contains for wildcard pattern matching with Aspose.Cells | search cell values with a pattern in Excel using Aspose.Cells Find method
// Tags: Aspose.Cells FindOptions LookAtType.Contains | Excel column L range L1-L100 search C# | wildcard pattern matching in .xlsx with Aspose.Cells | restrict Find method to specific rows Aspose.Cells | C# find cells by substring using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace FindWithWildcardsDemo
{
    // The example loads an Excel workbook, configures FindOptions to search cell values using the wildcard pattern "*2023*", and scans column L from L1 to L100 to locate the first matching cell, reporting its address or indicating that no match was found.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";

            // Ensure the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the search pattern with wildcards.
                const string pattern = "*2023*";

                // Configure FindOptions (wildcards are supported by default in Aspose.Cells).
                FindOptions findOptions = new FindOptions
                {
                    LookInType = LookInType.Values,   // Search cell values.
                    LookAtType = LookAtType.Contains   // Match if the pattern is contained in the cell.
                };

                // Start searching from the first cell of column L (L1).
                Cell startCell = worksheet.Cells["L1"];
                Cell foundCell = null;

                // Iterate through the column until row 100 (index 99) is exceeded.
                while (true)
                {
                    Cell temp = worksheet.Cells.Find(pattern, startCell, findOptions);
                    if (temp == null)
                        break; // No more matches.

                    // Verify the match is within the desired range L1:L100.
                    if (temp.Column == 11 && temp.Row <= 99)
                    {
                        foundCell = temp;
                        break;
                    }

                    // Move the start cell to the next cell after the current match.
                    int nextRow = temp.Row;
                    int nextCol = temp.Column + 1;
                    if (nextCol > worksheet.Cells.MaxColumn)
                    {
                        nextRow++;
                        nextCol = 0;
                    }
                    startCell = worksheet.Cells[nextRow, nextCol];
                }

                if (foundCell != null)
                {
                    Console.WriteLine($"Pattern \"{pattern}\" found at address: {foundCell.Name}");
                }
                else
                {
                    Console.WriteLine($"Pattern \"{pattern}\" was not found in the range L1:L100.");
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
