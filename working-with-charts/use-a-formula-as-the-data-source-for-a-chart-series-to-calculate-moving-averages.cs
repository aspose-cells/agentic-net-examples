using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Create a style for date formatting (built‑in date format)
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Number = 14;

            // Populate sample data (Date in column A, Value in column B)
            for (int i = 0; i < 12; i++)
            {
                // Date: start from 2023-01-01, increment by 1 month
                DateTime dt = new DateTime(2023, 1, 1).AddMonths(i);
                Cell dateCell = sheet.Cells[i + 1, 0];
                dateCell.PutValue(dt);
                dateCell.SetStyle(dateStyle);

                // Simple deterministic value
                double val = 50 + (i * 7) % 100;
                sheet.Cells[i + 1, 1].PutValue(val);
            }

            // Add a header row
            sheet.Cells[0, 0].PutValue("Date");
            sheet.Cells[0, 1].PutValue("Value");
            sheet.Cells[0, 2].PutValue("3‑Period Moving Avg");

            // Insert moving average formulas in column C (3‑period simple moving average)
            // For rows 3..12 (index 2..11) calculate AVERAGE of the current and previous two values
            for (int row = 2; row < 12; row++)
            {
                // Excel formula uses A1 style; column B is the source values
                // Example for row 3 (index 2): =AVERAGE(B2:B4)
                string formula = $"=AVERAGE(B{row}:B{row + 2})";
                sheet.Cells[row + 1, 2].Formula = formula;
            }

            // Calculate all formulas so that the moving average values are materialized
            workbook.CalculateFormula();

            // Add a line chart to display the moving average
            int chartIndex = sheet.Charts.Add(ChartType.Line, 0, 4, 20, 12);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "3‑Period Moving Average";

            // Define the series: X values = Dates (A2:A13), Y values = Moving Avg (C2:C13)
            string sheetName = sheet.Name;
            string xRange = $"='{sheetName}'!$A$2:$A$13";
            string yRange = $"='{sheetName}'!$C$2:$C$13";

            // Add the series and set its data source ranges
            int seriesIndex = chart.NSeries.Add(yRange, true);
            chart.NSeries[seriesIndex].XValues = xRange;
            chart.NSeries[seriesIndex].Name = "Moving Avg";

            // Save the workbook
            string outFile = "MovingAverageChart.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to {outFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}