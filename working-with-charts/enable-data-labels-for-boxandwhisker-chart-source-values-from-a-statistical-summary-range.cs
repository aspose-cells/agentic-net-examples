// Title: How to link median values as data labels for a Box‑and‑Whisker chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add data labels to box plot from a cell range | link median column to box and whisker chart data labels in .NET | set custom font and position for chart data labels in Aspose.Cells | display statistical summary as data labels on box‑and‑whisker chart C# | hide default values and show linked cell range for chart series Aspose.Cells
// Tags: box-and-whisker chart data labels Aspose.Cells | linked cell range for chart series C# | median values as chart labels Aspose.Cells | custom data label font styling Aspose.Cells | set data label position outside end Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace BoxAndWhiskerDataLabelsDemo
{
    // The example creates a workbook, fills raw data and a median column, adds a box‑and‑whisker (or column) chart, and configures the first series to hide default values, enable data labels linked to the median cells, apply dark‑red bold font, set the label position to outside end, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for three categories (A, B, C)
                //    Column A – Category names
                //    Columns B‑D – Raw values for each category (each column is a series)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value1");
                sheet.Cells["C1"].PutValue("Value2");
                sheet.Cells["D1"].PutValue("Value3");

                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                // Sample raw values
                sheet.Cells["B2"].PutValue(12);
                sheet.Cells["B3"].PutValue(15);
                sheet.Cells["B4"].PutValue(14);

                sheet.Cells["C2"].PutValue(18);
                sheet.Cells["C3"].PutValue(22);
                sheet.Cells["C4"].PutValue(19);

                sheet.Cells["D2"].PutValue(25);
                sheet.Cells["D3"].PutValue(28);
                sheet.Cells["D4"].PutValue(27);

                // 3. Prepare a statistical summary range (median values) for data labels
                sheet.Cells["E1"].PutValue("Median");
                sheet.Cells["E2"].PutValue(15); // Median for Category A
                sheet.Cells["E3"].PutValue(20); // Median for Category B
                sheet.Cells["E4"].PutValue(26); // Median for Category C

                // 4. Add a chart
                // NOTE: If your Aspose.Cells version supports Box‑and‑Whisker charts,
                // replace ChartType.Column with ChartType.BoxAndWhisker.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 26, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart (raw values B2:D4)
                chart.NSeries.Add("B2:D4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Enable data labels and link them to the median values
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = false;               // Hide default value label
                series.DataLabels.ShowCellRange = true;            // Enable linked cell range
                series.DataLabels.LinkedSource = "E2:E4";          // Link to median values
                series.DataLabels.Font.Color = Color.DarkRed;      // Optional styling
                series.DataLabels.Font.IsBold = true;
                series.DataLabels.Position = LabelPositionType.OutsideEnd;

                // 6. Save the workbook
                string outputPath = "BoxAndWhisker_WithDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
