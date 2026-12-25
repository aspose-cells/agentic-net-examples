using System;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineGroupJsonDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill a 5x5 range with incremental numbers
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // ------------------------------------------------------------
                // 2. Add a sparkline group (Line type) that references the data
                // ------------------------------------------------------------
                // Sparkline data range: A1:E5
                // Destination range (where sparklines will appear): G1:G5
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,               // Sparkline type
                    "A1:E5",                          // Data range
                    false,                            // No vertical axis
                    CellArea.CreateCellArea("G1", "G5") // Destination cells
                );

                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Configure a few visual settings for demonstration
                sparklineGroup.ShowFirstPoint = true;
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.LineWeight = 1.5;
                sparklineGroup.PresetStyle = SparklinePresetStyleType.Style5; // valid enum
                sparklineGroup.DisplayHidden = false;

                // ------------------------------------------------------------
                // 3. Serialize the SparklineGroup settings to JSON
                // ------------------------------------------------------------
                var groupInfo = new
                {
                    sparklineGroup.ShowFirstPoint,
                    sparklineGroup.ShowHighPoint,
                    sparklineGroup.ShowLowPoint,
                    sparklineGroup.LineWeight,
                    PresetStyle = sparklineGroup.PresetStyle.ToString(),
                    sparklineGroup.DisplayHidden
                };

                string json = JsonSerializer.Serialize(groupInfo, new JsonSerializerOptions { WriteIndented = true });

                // ------------------------------------------------------------
                // 4. Output the JSON string (could be saved to a file or DB)
                // ------------------------------------------------------------
                Console.WriteLine("=== SparklineGroup Settings (JSON) ===");
                Console.WriteLine(json);
                Console.WriteLine("=== End of JSON ===");

                // Optional: Save the workbook to verify the sparkline appears correctly
                workbook.Save("SparklineDemo.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook with sparkline saved as 'SparklineDemo.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}