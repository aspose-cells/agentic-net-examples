using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data for the chart
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Value");
            cells["A2"].PutValue("A");
            cells["A3"].PutValue("B");
            cells["A4"].PutValue("C");
            cells["B2"].PutValue(10);
            cells["B3"].PutValue(20);
            cells["B4"].PutValue(30);

            // Add a column chart positioned below the data (starting at row 6)
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Customize the legend
            Legend legend = chart.Legend;
            legend.IsAutomaticSize = false;                     // Disable automatic sizing
            legend.Position = LegendPositionType.Top;           // Place legend at the top of the chart
            legend.Height = 300;                                // Height of the legend area
            legend.Width = 400;                                 // Width of the legend area
            legend.Font.Size = 12;                              // Font size for legend text
            legend.Font.IsBold = true;                          // Bold legend text
            legend.Text = "Sales Data";                         // Optional custom text (for demonstration)

            // Freeze the rows that contain the legend.
            // The legend is positioned in the top rows of the worksheet; we freeze the first 5 rows.
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Row and column are zero‑based indexes of the cell where the split occurs.
            // Here we split after row 5 (i.e., freeze rows 0‑4) and keep all columns unfrozen.
            worksheet.FreezePanes(5, 0, 5, 0);

            // Save the workbook
            string outputPath = "ChartWithLegendAndFrozenRows.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}