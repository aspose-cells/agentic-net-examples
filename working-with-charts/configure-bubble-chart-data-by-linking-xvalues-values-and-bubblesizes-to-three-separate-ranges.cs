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

            // -------------------------------------------------
            // Populate data for the bubble chart
            // Column A : X values
            // Column B : Y values (the series values)
            // Column C : Bubble sizes
            // -------------------------------------------------
            worksheet.Cells["A1"].PutValue("X Values");
            worksheet.Cells["B1"].PutValue("Y Values");
            worksheet.Cells["C1"].PutValue("Bubble Sizes");

            // Sample data rows 2‑6
            for (int row = 2; row <= 6; row++)
            {
                int index = row - 1; // 1‑based index for readability
                worksheet.Cells[row - 1, 0].PutValue(index);               // X = 1,2,3,4,5
                worksheet.Cells[row - 1, 1].PutValue(index * 10);          // Y = 10,20,30,40,50
                worksheet.Cells[row - 1, 2].PutValue(index * 0.5);         // Size = 0.5,1,1.5,2,2.5
            }

            // -------------------------------------------------
            // Add a Bubble chart to the worksheet
            // -------------------------------------------------
            int chartIndex = worksheet.Charts.Add(ChartType.Bubble, 8, 0, 25, 15);
            Chart bubbleChart = worksheet.Charts[chartIndex];
            bubbleChart.Title.Text = "Bubble Chart with Separate X, Y, and Size Ranges";

            // Add a series using the Y values range.
            // The second argument (true) indicates that the data is in rows.
            int seriesIndex = bubbleChart.NSeries.Add("B2:B6", true);
            Series series = bubbleChart.NSeries[seriesIndex];

            // Link the X values and bubble sizes to their own ranges.
            series.XValues = "A2:A6";          // X‑axis data
            series.BubbleSizes = "C2:C6";     // Bubble size data
            series.Name = "Demo Series";

            // Optional: control how the bubble size is interpreted (area or width)
            series.SizeRepresents = BubbleSizeRepresents.SizeIsArea;

            // Save the workbook
            string outputPath = "BubbleChartConfigured.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}