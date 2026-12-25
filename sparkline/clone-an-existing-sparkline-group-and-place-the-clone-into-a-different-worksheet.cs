using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for SparklineGroup, SparklineType, etc.

namespace SparklineCloneDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "SparklineCloneResult.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceData";

                // Fill column A with numeric data (A1:A10)
                for (int i = 0; i < 10; i++)
                {
                    sourceSheet.Cells[i, 0].PutValue(i + 1); // A1 = 1, A2 = 2, ...
                }

                // ------------------------------------------------------------
                // 2. Add a sparkline group to the source worksheet.
                //    Sparkline type: Line
                //    Data range:   A1:A10
                //    Location range (where sparklines will appear): B1:B10
                // ------------------------------------------------------------
                CellArea sourceLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 9,
                    StartColumn = 1,
                    EndColumn = 1
                };

                int sourceGroupIndex = sourceSheet.SparklineGroups.Add(
                    SparklineType.Line,   // Sparkline type
                    "A1:A10",             // Data range
                    false,                // isVertical
                    sourceLocation);      // Location range

                SparklineGroup sourceGroup = sourceSheet.SparklineGroups[sourceGroupIndex];

                // Optional: customize the source sparkline group (e.g., show markers and set series color)
                sourceGroup.ShowMarkers = true;
                CellsColor seriesColor = workbook.CreateCellsColor();
                seriesColor.Color = Color.Red;
                sourceGroup.SeriesColor = seriesColor;

                // ------------------------------------------------------------
                // 3. Create a new worksheet that will receive the cloned group.
                // ------------------------------------------------------------
                Worksheet destSheet = workbook.Worksheets.Add("ClonedSparklines");

                // ------------------------------------------------------------
                // 4. Add a cloned sparkline group to the destination worksheet.
                //    Use the same type, data range and location range as the source.
                // ------------------------------------------------------------
                CellArea destLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 9,
                    StartColumn = 1,
                    EndColumn = 1
                };

                int destGroupIndex = destSheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A1:A10",
                    false,
                    destLocation);

                SparklineGroup destGroup = destSheet.SparklineGroups[destGroupIndex];

                // Copy visual settings from the source group
                destGroup.ShowMarkers = sourceGroup.ShowMarkers;
                destGroup.SeriesColor = sourceGroup.SeriesColor;

                Console.WriteLine($"Cloned sparkline group added to worksheet '{destSheet.Name}' at index {destGroupIndex}.");

                // ------------------------------------------------------------
                // 5. Ensure output directory exists and save the workbook.
                // ------------------------------------------------------------
                try
                {
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console.
                Console.WriteLine("An error occurred while cloning the sparkline group:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}