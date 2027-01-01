// Title: Copy a sparkline group from Sheet1 to Sheet2 in Aspose.Cells for .NET (C#) while preserving data ranges and formatting
// Common Searches: Aspose.Cells C# copy sparkline group from one worksheet to another | how to duplicate Excel sparkline group with formatting using Aspose.Cells | preserve sparkline colors and settings when moving to a new sheet in .NET | sample code for copying sparkline groups between worksheets in Aspose.Cells | transfer sparkline data range and style to another worksheet with Aspose.Cells C#
// Tags: Aspose.Cells sparkline group duplication C# | sparkline formatting preservation Aspose.Cells | move sparkline between worksheets Aspose.Cells | sparkline data range transfer Aspose.Cells | retain sparkline colors Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineGroupCopyDemo
{
    // The example loads a workbook (or creates one), extracts the first sparkline group on Sheet1, creates Sheet2 if needed, adds a matching sparkline group on Sheet2, copies each sparkline's data range and location, replicates all display and color settings from the source group, and saves the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load the source workbook (or create a sample one if it does not exist)
                // -----------------------------------------------------------------
                const string sourcePath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    // Create a sample workbook with a sparkline group on Sheet1
                    workbook = CreateSampleWorkbook();
                    workbook.Save(sourcePath);
                    Console.WriteLine($"Sample workbook created at '{sourcePath}'.");
                }

                // -----------------------------------------------------------------
                // 2. Get the source worksheet and the first sparkline group
                // -----------------------------------------------------------------
                Worksheet srcSheet = workbook.Worksheets["Sheet1"];
                if (srcSheet == null)
                    throw new InvalidOperationException("Source worksheet 'Sheet1' not found.");

                if (srcSheet.SparklineGroups.Count == 0)
                    throw new InvalidOperationException("No sparkline groups found on Sheet1.");

                SparklineGroup srcGroup = srcSheet.SparklineGroups[0];

                // -----------------------------------------------------------------
                // 3. Add destination worksheet (Sheet2) if it does not already exist
                // -----------------------------------------------------------------
                Worksheet destSheet = workbook.Worksheets["Sheet2"];
                if (destSheet == null)
                {
                    int destIndex = workbook.Worksheets.Add();
                    destSheet = workbook.Worksheets[destIndex];
                    destSheet.Name = "Sheet2";
                }

                // -----------------------------------------------------------------
                // 4. Create a new sparkline group on the destination sheet with the same type
                // -----------------------------------------------------------------
                Sparkline firstSrcSparkline = srcGroup.Sparklines[0];
                CellArea groupLocation = new CellArea
                {
                    StartRow = firstSrcSparkline.Row,
                    EndRow = firstSrcSparkline.Row,
                    StartColumn = firstSrcSparkline.Column,
                    EndColumn = firstSrcSparkline.Column
                };

                // The Add method requires: type, dataRange (dummy), isVertical, location.
                // Since SparklineGroup does not expose IsVertical, we use false as a default.
                int destGroupIndex = destSheet.SparklineGroups.Add(
                    srcGroup.Type,
                    firstSrcSparkline.DataRange,
                    false,
                    groupLocation);

                SparklineGroup destGroup = destSheet.SparklineGroups[destGroupIndex];

                // -----------------------------------------------------------------
                // 5. Copy each sparkline (data range and location) from source to destination
                // -----------------------------------------------------------------
                foreach (Sparkline srcSparkline in srcGroup.Sparklines)
                {
                    destGroup.Sparklines.Add(srcSparkline.DataRange, srcSparkline.Row, srcSparkline.Column);
                }

                // -----------------------------------------------------------------
                // 6. Copy formatting and display settings from source group to destination group
                // -----------------------------------------------------------------
                destGroup.DisplayHidden = srcGroup.DisplayHidden;
                destGroup.FirstPointColor = CloneColor(workbook, srcGroup.FirstPointColor);
                destGroup.HighPointColor = CloneColor(workbook, srcGroup.HighPointColor);
                destGroup.LowPointColor = CloneColor(workbook, srcGroup.LowPointColor);
                destGroup.SeriesColor = CloneColor(workbook, srcGroup.SeriesColor);
                destGroup.MarkersColor = CloneColor(workbook, srcGroup.MarkersColor);
                destGroup.NegativePointsColor = CloneColor(workbook, srcGroup.NegativePointsColor);
                destGroup.HorizontalAxisColor = CloneColor(workbook, srcGroup.HorizontalAxisColor);
                destGroup.LineWeight = srcGroup.LineWeight;
                destGroup.PresetStyle = srcGroup.PresetStyle;
                destGroup.PlotEmptyCellsType = srcGroup.PlotEmptyCellsType;
                destGroup.PlotRightToLeft = srcGroup.PlotRightToLeft;
                destGroup.ShowFirstPoint = srcGroup.ShowFirstPoint;
                destGroup.ShowHighPoint = srcGroup.ShowHighPoint;
                destGroup.ShowLowPoint = srcGroup.ShowLowPoint;
                destGroup.ShowLastPoint = srcGroup.ShowLastPoint;
                destGroup.ShowNegativePoints = srcGroup.ShowNegativePoints;
                destGroup.ShowMarkers = srcGroup.ShowMarkers;
                destGroup.ShowHorizontalAxis = srcGroup.ShowHorizontalAxis;
                destGroup.HorizontalAxisDateRange = srcGroup.HorizontalAxisDateRange;

                // -----------------------------------------------------------------
                // 7. Save the workbook with the copied sparkline group
                // -----------------------------------------------------------------
                const string outputPath = "output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Sparkline group successfully copied to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Sheet1";

            // Populate sample data in row 1 (A1:D1)
            ws.Cells["A1"].PutValue(5);
            ws.Cells["B1"].PutValue(2);
            ws.Cells["C1"].PutValue(8);
            ws.Cells["D1"].PutValue(3);

            // Define where the sparkline will be placed (E1)
            CellArea location = new CellArea
            {
                StartRow = 0,
                EndRow = 0,
                StartColumn = 4,
                EndColumn = 4
            };

            // Add a sparkline group (Line type) and a single sparkline
            int groupIdx = ws.SparklineGroups.Add(SparklineType.Line, "A1:D1", false, location);
            SparklineGroup group = ws.SparklineGroups[groupIdx];
            group.Sparklines.Add("A1:D1", 0, 4);

            // Apply a few formatting options for demonstration
            group.ShowHighPoint = true;
            group.ShowLowPoint = true;

            CellsColor highColor = wb.CreateCellsColor();
            highColor.Color = Color.Green;
            group.HighPointColor = highColor;

            CellsColor lowColor = wb.CreateCellsColor();
            lowColor.Color = Color.Red;
            group.LowPointColor = lowColor;

            CellsColor seriesColor = wb.CreateCellsColor();
            seriesColor.Color = Color.Orange;
            group.SeriesColor = seriesColor;

            group.LineWeight = 1.0;

            return wb;
        }

        private static CellsColor CloneColor(Workbook wb, CellsColor src)
        {
            if (src == null) return null;
            CellsColor clone = wb.CreateCellsColor();
            clone.Color = src.Color;
            clone.ThemeColor = src.ThemeColor;
            return clone;
        }
    }
}
