// Title: C# unit test to verify that adding a sparkline increments the SparklineGroup Sparklines.Count by one using Aspose.Cells
// Common Searches: how to write a unit test for adding a sparkline in Aspose.Cells C# | verify sparkline count increases after adding sparkline using Aspose.Cells API | Aspose.Cells C# sparkline group count unit test example | unit testing SparklineGroup.Sparklines.Count increment in .NET | C# test that SparklineGroup adds exactly one sparkline
// Tags: Aspose.Cells sparkline collection count verification | C# SparklineGroup addition verification | SparklineGroup Sparklines.Count increment Aspose.Cells | validate sparkline collection size C# | Aspose.Cells sparkline unit testing

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineUnitTest
{
    // The example creates a new Workbook, fills cells A1:D1 with data, defines a destination cell in column E, adds a line‑type SparklineGroup, records the Sparklines.Count before adding, adds a single sparkline to the group, checks the returned index, records the count after addition, and returns true only if the count increased by exactly one.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                bool result = TestAddingSparklineIncreasesCountByOne();
                Console.WriteLine(result
                    ? "Test Passed: Sparkline count increased by exactly one."
                    : "Test Failed: Sparkline count did not increase as expected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test Encountered an Exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>True if the count increased by one; otherwise false.</returns>
        static bool TestAddingSparklineIncreasesCountByOne()
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data that the sparkline will reference
            worksheet.Cells["A1"].PutValue(5);
            worksheet.Cells["B1"].PutValue(2);
            worksheet.Cells["C1"].PutValue(1);
            worksheet.Cells["D1"].PutValue(3);

            // Define the destination cell area where the sparkline will be placed (e.g., column E, row 1)
            CellArea destinationArea = new CellArea
            {
                StartColumn = 4, // Column E (0‑based index)
                EndColumn = 4,
                StartRow = 0,    // Row 1 (0‑based index)
                EndRow = 0
            };

            // Add a sparkline group of type Line; initially it contains no sparklines
            int groupIndex = worksheet.SparklineGroups.Add(
                SparklineType.Line,
                "A1:D1",          // Data range for the group
                false,            // No markers
                destinationArea   // Destination area for the sparklines
            );

            SparklineGroup sparklineGroup = worksheet.SparklineGroups[groupIndex];

            // Capture the count before adding a new sparkline
            int countBefore = sparklineGroup.Sparklines.Count;

            // Add a sparkline to the group; the method returns the index of the newly added sparkline
            int sparklineIndex = sparklineGroup.Sparklines.Add(
                worksheet.Name + "!A1:D1", // Data range for this sparkline
                0,                         // Row index where the sparkline will appear (row 1)
                4                          // Column index where the sparkline will appear (column E)
            );

            // Verify that the returned index is valid
            if (sparklineIndex < 0 || sparklineIndex >= sparklineGroup.Sparklines.Count)
                throw new InvalidOperationException("Sparkline was not added correctly.");

            // Capture the count after adding the sparkline
            int countAfter = sparklineGroup.Sparklines.Count;

            // The count should have increased by exactly one
            return (countAfter - countBefore) == 1;
        }
    }
}
