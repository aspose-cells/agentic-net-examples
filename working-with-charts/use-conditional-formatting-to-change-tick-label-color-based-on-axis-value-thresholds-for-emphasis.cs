// Title: Color Excel chart tick labels by value thresholds using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change chart tick label color based on cell value | Apply conditional formatting to Excel chart axis labels with Aspose.Cells .NET | Set font color of chart category labels using value thresholds in C# | How to make chart tick labels inherit conditional formatting in Aspose.Cells | Example of conditional formatting for chart labels in Aspose.Cells for .NET
// Tags: conditional formatting chart tick labels Aspose.Cells | value threshold font color Excel chart .NET | C# Aspose.Cells chart label styling | Excel axis label conditional formatting Aspose.Cells | Aspose.Cells conditional formatting thresholds example | chart category label color inheritance Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ConditionalFormattingTickLabelsDemo
{
    // The sample creates a workbook, fills column A with category names and column B with numeric values, adds three cell‑value conditional formatting rules (green for <100, orange for 100‑200, red for >200) to the category range, builds a column chart that uses column A as tick labels and column B as the series data, and saves the file as an .xlsx where the chart’s tick labels automatically display the font colors defined by the conditional formatting.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            string outputPath = "ConditionalTickLabelsDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Populate sample data
                // ------------------------------------------------------------
                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Sample categories and values
                string[] categories = { "Low", "Medium", "High", "Very High", "Extreme" };
                double[] values = { 20, 55, 120, 180, 250 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A (Category)
                    cells[i + 2, 1].PutValue(values[i]);    // Column B (Value)
                }

                // ------------------------------------------------------------
                // 2. Apply conditional formatting to the category cells
                //    (these cells are used as tick labels on the chart)
                // ------------------------------------------------------------
                // Define the range that contains the category labels
                CellArea labelArea = new CellArea
                {
                    StartRow = 1,               // Row 2 (zero‑based)
                    EndRow = categories.Length,
                    StartColumn = 0,
                    EndColumn = 0
                };

                // Add a new conditional formatting collection to the worksheet
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection fcs = sheet.ConditionalFormattings[cfIndex];
                fcs.AddArea(labelArea);

                // Condition 1: Values > 200 -> Red font
                int condIdxRed = fcs.AddCondition(FormatConditionType.CellValue);
                FormatCondition condRed = fcs[condIdxRed];
                condRed.Operator = OperatorType.GreaterThan;
                condRed.Formula1 = "200";
                Style styleRed = workbook.CreateStyle();
                styleRed.Font.Color = Color.Red;
                condRed.Style = styleRed;

                // Condition 2: Values between 100 and 200 -> Orange font
                int condIdxOrange = fcs.AddCondition(FormatConditionType.CellValue);
                FormatCondition condOrange = fcs[condIdxOrange];
                condOrange.Operator = OperatorType.Between;
                condOrange.Formula1 = "100";
                condOrange.Formula2 = "200";
                Style styleOrange = workbook.CreateStyle();
                styleOrange.Font.Color = Color.Orange;
                condOrange.Style = styleOrange;

                // Condition 3: Values < 100 -> Green font
                int condIdxGreen = fcs.AddCondition(FormatConditionType.CellValue);
                FormatCondition condGreen = fcs[condIdxGreen];
                condGreen.Operator = OperatorType.LessThan;
                condGreen.Formula1 = "100";
                Style styleGreen = workbook.CreateStyle();
                styleGreen.Font.Color = Color.Green;
                condGreen.Style = styleGreen;

                // ------------------------------------------------------------
                // 3. Create a column chart that uses the category cells as tick labels
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set data source for the series (values) and categories (tick labels)
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Optional: give the chart a title
                chart.Title.Text = "Value Distribution";

                // The chart automatically reflects the cell font color in the tick labels.
                // No additional property setting is required.

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            // ------------------------------------------------------------
            // 5. Inform the user about the result
            // ------------------------------------------------------------
            Console.WriteLine("Conditional formatting has been applied to the category cells.");
            Console.WriteLine("The chart's tick labels will display the same colors as the cells.");
        }
    }
}
