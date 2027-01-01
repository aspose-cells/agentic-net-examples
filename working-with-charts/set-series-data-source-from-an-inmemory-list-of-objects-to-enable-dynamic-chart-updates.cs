// Title: Create and refresh an Aspose.Cells column chart from an in‑memory List<DataItem> in C#
// Common Searches: how to generate an Excel column chart from a List of objects using Aspose.Cells C# | update Aspose.Cells chart data source after modifying the underlying list in .NET | write a collection of POCOs to worksheet ranges for charting with Aspose.Cells | programmatically change NSeries values and category data in an Aspose.Cells chart | dynamic Excel chart that reflects changes in a C# data list using Aspose.Cells
// Tags: Aspose.Cells column chart from List<DataItem> | dynamic chart data source Aspose.Cells .NET | write POCO collection to worksheet range Aspose.Cells | update NSeries values programmatically Aspose.Cells | Excel chart refresh after data list change C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDynamicChart
{
    // Simple POCO representing a data point
    // The example writes a List<DataItem> to a worksheet, creates a column chart using the generated ranges, saves the workbook, then modifies the list, rewrites the worksheet, updates the chart's NSeries values and category data, and saves the updated workbook.
    public class DataItem
    {
        public string Category { get; set; }
        public double Value { get; set; }

        public DataItem(string category, double value)
        {
            Category = category;
            Value = value;
        }
    }

    class Program
    {
        // Writes the list of DataItem objects to the worksheet starting at the specified row.
        // Returns the address of the value range (e.g. "B2:B5") and the category range (e.g. "A2:A5").
        private static (string valueRange, string categoryRange) WriteDataToWorksheet(Worksheet sheet, List<DataItem> data, int startRow)
        {
            Cells cells = sheet.Cells;
            int row = startRow;

            // Write header
            cells[row, 0].PutValue("Category");
            cells[row, 1].PutValue("Value");
            row++;

            // Write data rows
            foreach (var item in data)
            {
                cells[row, 0].PutValue(item.Category);
                cells[row, 1].PutValue(item.Value);
                row++;
            }

            // Build range strings (Excel A1 style)
            string firstDataRow = (startRow + 2).ToString(); // +2 because of header row and 1‑based indexing
            string lastDataRow = (row - 1).ToString();

            string categoryRange = $"A{firstDataRow}:A{lastDataRow}";
            string valueRange = $"B{firstDataRow}:B{lastDataRow}";

            return (valueRange, categoryRange);
        }

        // Creates a column chart based on the supplied data ranges.
        private static Chart CreateChart(Worksheet sheet, string valueRange, string categoryRange, int topRow, int leftColumn, int bottomRow, int rightColumn)
        {
            // Add a chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, topRow, leftColumn, bottomRow, rightColumn);
            Chart chart = sheet.Charts[chartIndex];

            // Set the series data source (values) and category axis data
            chart.NSeries.Add(valueRange, true);
            chart.NSeries.CategoryData = categoryRange;

            // Optional: give the series a name
            chart.NSeries[0].Name = "Sample Series";

            // Adjust some visual properties
            chart.Title.Text = "Dynamic Data Chart";
            chart.Legend.Position = LegendPositionType.Bottom;

            return chart;
        }

        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare an in‑memory list of objects
                List<DataItem> data = new List<DataItem>
                {
                    new DataItem("Jan", 120),
                    new DataItem("Feb", 150),
                    new DataItem("Mar", 180),
                    new DataItem("Apr", 130)
                };

                // 2. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Write the data to the worksheet and obtain the ranges
                var ranges = WriteDataToWorksheet(sheet, data, startRow: 0);
                string valueRange = ranges.valueRange;       // e.g. "B2:B5"
                string categoryRange = ranges.categoryRange; // e.g. "A2:A5"

                // 4. Create a chart that uses those ranges
                Chart chart = CreateChart(sheet, valueRange, categoryRange,
                                          topRow: 6, leftColumn: 0, bottomRow: 20, rightColumn: 8);

                // 5. Save the workbook with the initial chart
                string outputPath1 = "DynamicChart_Initial.xlsx";
                workbook.Save(outputPath1, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved to {outputPath1}");

                // ------------------------------------------------------------
                // Simulate a dynamic update: modify the in‑memory list,
                // rewrite the worksheet cells, and refresh the chart.
                // ------------------------------------------------------------

                // 6. Update the data list (e.g., new month values)
                data = new List<DataItem>
                {
                    new DataItem("May", 200),
                    new DataItem("Jun", 170),
                    new DataItem("Jul", 190),
                    new DataItem("Aug", 210),
                    new DataItem("Sep", 160)
                };

                // 7. Overwrite previous data rows (clearing is optional)
                // Note: Aspose.Cells automatically overwrites existing cells,
                // so an explicit clear is not required.

                // 8. Write the new data starting again at row 0
                ranges = WriteDataToWorksheet(sheet, data, startRow: 0);
                valueRange = ranges.valueRange;
                categoryRange = ranges.categoryRange;

                // 9. Update the chart's data source to point to the new ranges
                chart.NSeries[0].Values = valueRange;
                chart.NSeries.CategoryData = categoryRange;
                chart.Title.Text = "Dynamic Data Chart (Updated)";

                // 10. Save the workbook after the update
                string outputPath2 = "DynamicChart_Updated.xlsx";
                workbook.Save(outputPath2, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved to {outputPath2}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
