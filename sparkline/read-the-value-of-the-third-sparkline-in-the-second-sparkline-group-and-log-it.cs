// Title: C# example: Read and log the third sparkline of the second sparkline group with Aspose.Cells
// Common Searches: C# Aspose.Cells read third sparkline from second sparkline group | How to get sparkline location and data range using Aspose.Cells in .NET | Access sparkline collection by index Aspose.Cells C# example | Retrieve first cell value of a sparkline data range with Aspose.Cells | Save workbook after reading sparkline information Aspose.Cells C#
// Tags: read sparkline by index Aspose.Cells | sparkline group data range extraction C# | log sparkline location Aspose.Cells | retrieve first cell value from sparkline range | save workbook after sparkline processing Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineReader
{
    // The sample creates a workbook, adds two line sparkline groups each with three sparklines, accesses the third sparkline of the second group (index 2), logs its row, column, and data range, reads the value of the first cell in that data range, and saves the workbook as SparklineDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill some sample data for two rows (A1:D2)
                for (int row = 0; row < 2; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add the first sparkline group (will contain 3 sparklines)
                // -----------------------------------------------------------------
                int firstGroupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,          // type
                    "A1:D1",                     // data range
                    false,                       // ignore hidden cells
                    CellArea.CreateCellArea("F1", "F1") // location of the first sparkline
                );
                SparklineGroup firstGroup = sheet.SparklineGroups[firstGroupIndex];

                // Add three sparklines to the first group (placed in F1, G1, H1)
                firstGroup.Sparklines.Add("A1:D1", 0, 5); // F1
                firstGroup.Sparklines.Add("A1:D1", 0, 6); // G1
                firstGroup.Sparklines.Add("A1:D1", 0, 7); // H1

                // -----------------------------------------------------------------
                // 3. Add the second sparkline group (will also contain 3 sparklines)
                // -----------------------------------------------------------------
                int secondGroupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A2:D2",
                    false,
                    CellArea.CreateCellArea("F2", "F2")
                );
                SparklineGroup secondGroup = sheet.SparklineGroups[secondGroupIndex];

                // Add three sparklines to the second group (placed in F2, G2, H2)
                secondGroup.Sparklines.Add("A2:D2", 1, 5); // F2
                secondGroup.Sparklines.Add("A2:D2", 1, 6); // G2
                secondGroup.Sparklines.Add("A2:D2", 1, 7); // H2

                // -----------------------------------------------------------------
                // 4. Retrieve the third sparkline from the second sparkline group
                // -----------------------------------------------------------------
                // Sparkline collections are zero‑based, so index 2 is the third item.
                Sparkline thirdSparklineInSecondGroup = secondGroup.Sparklines[2];

                // Log useful information about the sparkline
                Console.WriteLine("=== Third Sparkline in Second Sparkline Group ===");
                Console.WriteLine($"Location (Cell): Row {thirdSparklineInSecondGroup.Row}, Column {thirdSparklineInSecondGroup.Column}");
                Console.WriteLine($"Data Range: {thirdSparklineInSecondGroup.DataRange}");

                // Optionally, read the first cell value of the data range for demonstration
                string firstCellAddress = GetFirstCellAddress(thirdSparklineInSecondGroup.DataRange);
                if (!string.IsNullOrEmpty(firstCellAddress))
                {
                    Cell firstCell = cells[firstCellAddress];
                    Console.WriteLine($"First cell in DataRange ({firstCellAddress}) value: {firstCell.Value}");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook (optional, just to verify the file)
                // -----------------------------------------------------------------
                string outputPath = "SparklineDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static string GetFirstCellAddress(string range)
        {
            if (string.IsNullOrWhiteSpace(range))
                return null;

            // Split by ':' – the part before ':' is the first cell.
            string[] parts = range.Split(':');
            return parts[0];
        }
    }
}
