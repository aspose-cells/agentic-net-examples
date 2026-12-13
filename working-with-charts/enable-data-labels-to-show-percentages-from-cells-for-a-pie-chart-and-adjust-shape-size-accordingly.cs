// Title: Create a pie chart in Aspose.Cells for .NET with data labels linked to worksheet percentage cells and a custom rectangular label shape
// Common Searches: Aspose.Cells C# link pie chart data labels to a cell range containing percentages | How to set a custom rectangular data label shape and font for a pie chart using Aspose.Cells .NET | Display calculated percentage values from worksheet cells as outside labels on a pie chart in C# | Aspose.Cells example for showing cell formulas as data labels on a pie chart | Adjust pie chart data label position and style programmatically with Aspose.Cells
// Tags: pie chart data labels linked to cells Aspose.Cells | custom rectangular label shape Aspose.Cells | outside label positioning Aspose.Cells pie chart | percentage cell formatting Aspose.Cells | link worksheet formulas to chart labels .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsPieChartDataLabels
{
    // The sample creates a workbook, adds categories, values and percentage formulas, formats the percentages, inserts a pie chart based on the values, links the data labels to the percentage cells (C2:C4) while disabling built‑in value/percentage displays, sets the label shape to a rectangle with a fixed dark‑blue 12‑pt font, positions the labels outside the slices, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file (adjust as needed)
            const string outputPath = "PieChartWithCellPercentages.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Column A – Category names
                // Column B – Values
                // Column C – Percentages (calculated from B)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["C1"].PutValue("Percent");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(30);

                // Calculate percentages in column C using a formula
                sheet.Cells["C2"].Formula = "=B2/SUM($B$2:$B$4)";
                sheet.Cells["C3"].Formula = "=B3/SUM($B$2:$B$4)";
                sheet.Cells["C4"].Formula = "=B4/SUM($B$2:$B$4)";

                // Force calculation so that the percentages are available for linking
                workbook.CalculateFormula();

                // Format column C as percentage with one decimal place
                Style percentStyle = workbook.CreateStyle();
                percentStyle.Number = 10; // Built‑in format for "0.0%"
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                // Apply style to the range C2:C4
                var percentRange = sheet.Cells.CreateRange("C2:C4");
                percentRange.ApplyStyle(percentStyle, flag);

                // 3. Add a pie chart
                // Position: rows 6‑20, columns 0‑6 (adjust as needed)
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 6, 0, 20, 6);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data range for the pie slices (values only)
                pieChart.NSeries.Add("B2:B4", true);
                // Set the category (labels) for the slices
                pieChart.NSeries.CategoryData = "A2:A4";

                // 4. Configure DataLabels to show percentages from cells
                DataLabels dataLabels = pieChart.NSeries[0].DataLabels;

                // Show the cell range (C2:C4) as the label text
                dataLabels.ShowCellRange = true;
                dataLabels.LinkedSource = "C2:C4";

                // Turn off the built‑in percentage and value displays
                dataLabels.ShowPercentage = false;
                dataLabels.ShowValue = false;

                // 5. Adjust the shape of each data label
                dataLabels.ShapeType = DataLabelShapeType.Rect;

                // Use a fixed font size
                dataLabels.AutoScaleFont = false;
                dataLabels.Font.Size = 12;
                dataLabels.Font.Color = System.Drawing.Color.DarkBlue;

                // Position the labels outside the pie slices for better readability
                dataLabels.Position = LabelPositionType.OutsideEnd;

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pie chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
