// Title: How to use Aspose.Cells FindOptions for wildcard '*2023*' search within column L (L1:L100) in C#
// Common Searches: Aspose.Cells C# find cells containing '2023' using wildcard pattern in a specific column range | C# wildcard search in Excel column L with Aspose.Cells FindOptions | How to limit Aspose.Cells Find method to range L1:L100 while using * wildcard | Search Excel worksheet for '*2023*' in column L using Aspose.Cells C# API | Case‑insensitive wildcard cell search in Aspose.Cells example
// Tags: FindOptions wildcard pattern configuration | restrict Find search to column L Aspose.Cells | C# Excel cell value search using Aspose.Cells | case‑insensitive lookup with FindOptions | search range L1:L100 Aspose.Cells example

using System;
using System.IO;
using Aspose.Cells;

namespace FindWildcardDemo
{
    // The sample loads (or creates) an Excel workbook, sets up FindOptions for a case‑insensitive value search, and uses the Find method to locate cells whose contents match the wildcard pattern "*2023*" within the L1:L100 range (column L). It iterates through all matches, prints each cell address and value, and demonstrates how to confine the search to a specific column range.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook.
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbook(inputFile);
                    Console.WriteLine($"Sample workbook created: {inputFile}");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure FindOptions to use wildcards.
                FindOptions findOptions = new FindOptions
                {
                    LookInType = LookInType.Values,   // Search within cell values.
                    CaseSensitive = false             // Case‑insensitive search.
                    // Wildcard processing is enabled automatically when the pattern contains '*'.
                };

                const string pattern = "*2023*";

                Console.WriteLine($"Searching for pattern \"{pattern}\" in range L1:L100...");

                // Start searching from the first cell of the range.
                Cell startCell = worksheet.Cells["L1"];
                Cell foundCell = worksheet.Cells.Find(pattern, startCell, findOptions);

                // Iterate through all matches within the specified range.
                while (foundCell != null && foundCell.Row <= 99 && foundCell.Column == 11) // Column L index = 11
                {
                    Console.WriteLine($"Found at {foundCell.Name}: \"{foundCell.StringValue}\"");

                    // Search for the next occurrence starting after the current cell.
                    foundCell = worksheet.Cells.Find(pattern, foundCell, findOptions);
                }

                Console.WriteLine("Search completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static void CreateSampleWorkbook(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate column L with sample data.
                for (int row = 0; row < 100; row++)
                {
                    string value = (row % 10 == 3)
                        ? $"Report_2023_Q{(row / 10) + 1}"
                        : $"Data_{row + 1}";

                    ws.Cells[row, 11].PutValue(value); // Column L is index 11 (0‑based).
                }

                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
