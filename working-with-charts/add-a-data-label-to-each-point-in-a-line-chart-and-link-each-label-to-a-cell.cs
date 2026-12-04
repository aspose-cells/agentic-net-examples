// Title: Add cell‑linked data labels to each point of a line chart with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# line chart add data label linked to a worksheet cell | link each point's label to a cell in an Excel line chart using Aspose.Cells | C# example for setting custom text for line chart points with Aspose.Cells | preserve cell formatting for chart data labels in Aspose.Cells .NET | how to use NumberFormatLinked property for chart point labels in Aspose.Cells
// Tags: Aspose.Cells line chart point data label linking | C# chart point linked source cell Aspose.Cells | Excel line chart custom labels via Aspose.Cells API | NumberFormatLinked property in Aspose.Cells charts | save workbook with linked data labels xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsLineChartDataLabels
{
    // The sample creates a workbook, fills columns A‑C with categories, values, and custom label text, adds a line chart based on the values, enables data labels for the series, and iterates through each chart point to link its label to the corresponding cell in column C while preserving the cell's formatting, then saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Category (X axis)
                // Column B – Values for the line chart
                // Column C – Custom label text to be linked to each point
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["C1"].PutValue("Label");

                string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] values = { 10, 20, 15, 30, 25 };
                string[] labels = { "Start", "Growth", "Mid", "Peak", "End" };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    sheet.Cells[$"A{row}"].PutValue(categories[i]);
                    sheet.Cells[$"B{row}"].PutValue(values[i]);
                    sheet.Cells[$"C{row}"].PutValue(labels[i]);
                }

                // Add a line chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Line, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and categories (X axis)
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // Enable data labels for the series (overall setting)
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = true; // Show the numeric value (optional)

                // Iterate through each point in the series and link its label to a cell
                for (int i = 0; i < series.Points.Count; i++)
                {
                    ChartPoint point = series.Points[i];

                    // Access the DataLabels object for the point
                    DataLabels pointLabel = point.DataLabels;

                    // Show the value (optional, can be omitted if only linked text is needed)
                    pointLabel.ShowValue = true;

                    // Link the label to the corresponding cell in column C (C2, C3, ...)
                    string linkedCell = $"C{i + 2}";
                    pointLabel.LinkedSource = linkedCell;

                    // Ensure the label uses the formatting from the linked cell
                    pointLabel.NumberFormatLinked = true;
                }

                // Save the workbook (CreateDirectory will create the folder if it does not exist)
                string outputPath = "Output/LineChartWithLinkedDataLabels.xlsx";
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
                {
                    CreateDirectory = true
                };
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
