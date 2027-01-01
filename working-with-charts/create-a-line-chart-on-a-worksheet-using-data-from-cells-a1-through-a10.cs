using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLineChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells A1 through A10 with sample numeric data
                for (int row = 0; row < 10; row++)
                {
                    // Cells are zero‑based indexed: column 0 = A, row 0 = 1st row
                    sheet.Cells[row, 0].PutValue(row + 1); // Values 1,2,...,10
                }

                // Add a line chart to the worksheet.
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                // The range string must include the sheet name; "Sheet1" is the default name.
                chart.NSeries.Add("=Sheet1!$A$1:$A$10", true);

                // Optional: give the chart a title
                chart.Title.Text = "Line Chart from A1:A10";

                // Save the workbook to a file
                string outputPath = "LineChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Line chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the line chart:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}