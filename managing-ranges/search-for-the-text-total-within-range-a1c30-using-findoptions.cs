// Title: Search for the word "Total" within cells A1:C30 using Aspose.Cells FindOptions in C#
// Common Searches: C# find the word "Total" in a specific range A1:C30 with Aspose.Cells | How to use Aspose.Cells FindOptions to search within a defined cell range in .NET | Aspose.Cells Cells.Find example for searching text inside A1:C30 | Locate a cell containing "Total" using LookInType.Values in Aspose.Cells C#
// Tags: Aspose.Cells FindOptions range search C# | search text in Excel range using Aspose.Cells | FindOptions LookInType Values example C# | validate cell location within A1:C30 Aspose.Cells | C# find string in worksheet cells Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace FindTextExample
{
    // The example loads (or creates) an Excel workbook, configures FindOptions to search only cell values, and uses Cells.Find starting from A1 to locate the string "Total". It then checks that the found cell lies inside the defined range A1:C30 and outputs the cell address or a not‑found message.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file. Change as needed.
            string filePath = "Sample.xlsx";

            try
            {
                // Ensure the file exists; if not, create a simple workbook with some data.
                if (!File.Exists(filePath))
                {
                    CreateSampleWorkbook(filePath);
                    Console.WriteLine($"Created sample workbook at '{filePath}'.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(filePath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Configure FindOptions.
                FindOptions findOptions = new FindOptions
                {
                    // Search only cell values.
                    LookInType = LookInType.Values
                    // The default LookAtType is Whole, which is sufficient for exact match.
                };

                // Start searching from the first cell (A1).
                Cell startCell = cells["A1"];
                Cell foundCell = cells.Find("Total", startCell, findOptions);

                // Define the search range A1:C30 (zero‑based indices).
                int startRow = 0, startColumn = 0, endRow = 29, endColumn = 2;

                // Verify that the found cell (if any) lies within the desired range.
                if (foundCell != null &&
                    foundCell.Row >= startRow && foundCell.Row <= endRow &&
                    foundCell.Column >= startColumn && foundCell.Column <= endColumn)
                {
                    Console.WriteLine($"Text \"Total\" found at cell {foundCell.Name} (Row {foundCell.Row + 1}, Column {foundCell.Column + 1}).");
                }
                else
                {
                    Console.WriteLine("Text \"Total\" was not found within the range A1:C30.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells c = ws.Cells;

                // Populate header cells.
                c["A1"].PutValue("Item");
                c["B1"].PutValue("Quantity");
                c["C1"].PutValue("Price");

                // Populate sample data.
                c["A2"].PutValue("Apple");
                c["B2"].PutValue(10);
                c["C2"].PutValue(0.5);

                c["A3"].PutValue("Banana");
                c["B3"].PutValue(5);
                c["C3"].PutValue(0.3);

                // Place the word "Total" somewhere inside A1:C30.
                c["B5"].PutValue("Total");
                c["C5"].Formula = "=SUM(C2:C4)";

                // Save the workbook.
                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
