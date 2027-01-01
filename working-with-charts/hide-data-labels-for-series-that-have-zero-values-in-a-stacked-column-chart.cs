// Title: Hide data labels for series with zero total in a stacked column chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells hide data labels for zero‑value series in stacked column chart C# | C# calculate series sum and suppress labels in Excel stacked column chart with Aspose.Cells | programmatically remove data labels from empty series in an Aspose.Cells chart | how to hide labels for series that total zero in a stacked column chart using Aspose.Cells .NET | stacked column chart label visibility control for zero‑sum series in C#
// Tags: hide zero‑series data labels Aspose.Cells | stacked column chart label suppression C# | calculate series total Aspose.Cells | Excel chart data label visibility .NET | Aspose.Cells zero‑sum series handling

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideZeroSeriesDataLabels
{
    // The example creates a workbook, adds sample data with zero and non‑zero values, builds a stacked column chart, enables data labels for all series, then iterates each series to sum its values; if a series total is zero, its data labels are hidden, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with some zero values
                // Categories (A column)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1 (B column) – non‑zero values
                sheet.Cells["B1"].PutValue("Product A");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(130);
                sheet.Cells["B5"].PutValue(140);

                // Series 2 (C column) – all zero values (should hide labels)
                sheet.Cells["C1"].PutValue("Product B");
                sheet.Cells["C2"].PutValue(0);
                sheet.Cells["C3"].PutValue(0);
                sheet.Cells["C4"].PutValue(0);
                sheet.Cells["C5"].PutValue(0);

                // Series 3 (D column) – mixed values (some zero, but total > 0)
                sheet.Cells["D1"].PutValue("Product C");
                sheet.Cells["D2"].PutValue(80);
                sheet.Cells["D3"].PutValue(0);
                sheet.Cells["D4"].PutValue(70);
                sheet.Cells["D5"].PutValue(0);

                // Add a stacked column chart (use ColumnStacked enum which is available in all versions)
                int chartIndex = sheet.Charts.Add(ChartType.ColumnStacked, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add the three series to the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Product A";

                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Product B";

                chart.NSeries.Add("D2:D5", true);
                chart.NSeries[2].Name = "Product C";

                // Set the category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Enable data labels for all series initially
                foreach (Series ser in chart.NSeries)
                {
                    ser.DataLabels.ShowValue = true;
                    ser.DataLabels.Position = LabelPositionType.OutsideEnd;
                }

                // Hide data labels for series whose total value is zero
                foreach (Series ser in chart.NSeries)
                {
                    string valueRange = ser.Values; // e.g., "B2:B5"
                    if (string.IsNullOrEmpty(valueRange))
                        continue; // safety check

                    double total = 0;
                    Aspose.Cells.Range cellsRange = sheet.Cells.CreateRange(valueRange);
                    foreach (Cell cell in cellsRange)
                    {
                        if (cell.Type == CellValueType.IsNumeric)
                            total += cell.DoubleValue;
                    }

                    // If the total is zero, hide the data labels for this series
                    ser.DataLabels.IsDeleted = Math.Abs(total) < 1e-10;
                }

                // Save the workbook (ensure the output directory exists)
                string outputPath = "StackedColumn_HideZeroSeriesLabels.xlsx";
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
