// Title: How to set a 2‑point line weight for a sparkline group in cell K7 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set sparkline line weight to 2 points in a specific cell | Change line thickness of a sparkline group located at K7 with Aspose.Cells | Programmatically adjust sparkline line weight in a .NET workbook | Find sparkline at cell K7 and apply custom line weight using Aspose.Cells API | Modify sparkline group formatting for a single cell in C#
// Tags: set sparkline line weight Aspose.Cells | sparkline group formatting C# | modify sparkline properties workbook | custom sparkline line thickness .NET | apply line weight to sparkline cell K7 | Aspose.Cells sparkline styling | adjust sparkline visual attributes C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineLineWeightDemo
{
    // The example loads an Excel workbook, locates the sparkline positioned at cell K7, sets its group's line weight to 2 points, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                return;
            }

            // Assume the sparkline is on the first worksheet; modify if necessary
            Worksheet sheet = workbook.Worksheets[0];

            // Target cell K7 (zero‑based indices: column K = 10, row 7 = 6)
            const int targetColumn = 10; // K
            const int targetRow = 6;     // 7

            bool weightApplied = false;

            // Iterate through all sparkline groups in the worksheet
            foreach (SparklineGroup group in sheet.SparklineGroups)
            {
                // Check each sparkline in the group
                foreach (Sparkline sparkline in group.Sparklines)
                {
                    if (sparkline.Row == targetRow && sparkline.Column == targetColumn)
                    {
                        // Apply custom line weight of 2 points
                        group.LineWeight = 2.0;
                        weightApplied = true;
                        Console.WriteLine($"Line weight set to 2 points for sparkline group containing cell K7.");
                        break;
                    }
                }

                if (weightApplied)
                    break;
            }

            if (!weightApplied)
            {
                Console.WriteLine("No sparkline found at cell K7. No changes were made.");
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
