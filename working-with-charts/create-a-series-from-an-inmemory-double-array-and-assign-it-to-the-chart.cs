// Title: How to create an Aspose.Cells chart series from an in‑memory double array in C#
// Common Searches: Aspose.Cells C# add chart series using a double[] without writing to worksheet | set NSeries.Values to an in‑memory array literal in Aspose.Cells .NET | create column chart from in‑memory data array with Aspose.Cells for .NET | assign in‑memory double array to chart series in Aspose.Cells C# example | populate Aspose.Cells chart series directly from a C# double array
// Tags: Aspose.Cells chart series from in-memory array | C# NSeries.Values assignment using array literal | create column chart with Aspose.Cells .NET | populate chart series without worksheet range Aspose.Cells | Excel array literal string for chart data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace InMemorySeriesDemo
{
    // The example demonstrates how to build a double[] in C#, convert it to an Excel array literal string, create a new Workbook, add a column chart, insert an empty series, assign the in‑memory values to the series via NSeries.Values, set a series name and optional category labels, and save the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------
                // 1. Prepare in‑memory data
                // -----------------------------
                double[] values = new double[] { 12.5, 23.0, 34.75, 45.0, 56.25 };

                // Convert the double array to an Excel‑compatible array literal string.
                // Excel array literals are enclosed in braces and values are comma‑separated.
                // Example: ={12.5,23,34.75,45,56.25}
                string arrayLiteral = "={" + string.Join(",", values) + "}";

                // -----------------------------
                // 2. Create a new workbook
                // -----------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Optional: add some category labels so the chart has X‑axis labels.
                sheet.Cells["A1"].PutValue("Category");
                for (int i = 0; i < values.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue("Item " + (i + 1));
                }

                // -----------------------------
                // 3. Add a chart to the worksheet
                // -----------------------------
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 1, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // -----------------------------
                // 4. Create a series from the in‑memory array
                // -----------------------------
                // Add an empty series first (the Add method requires a data range string,
                // but we will replace it with our array literal immediately).
                chart.NSeries.Add("", true); // true = series are plotted by column

                // Access the newly added series (it will be at index 0 because this is the first series)
                Series series = chart.NSeries[0];

                // Assign the in‑memory values to the series.
                series.Values = arrayLiteral;

                // Give the series a friendly name.
                series.Name = "In‑Memory Data";

                // Set the category (X‑axis) data to the labels we placed in column A.
                // This is optional; if omitted the chart will use default numeric categories.
                chart.NSeries.CategoryData = "A2:A" + (values.Length + 1);

                // -----------------------------
                // 5. Save the workbook
                // -----------------------------
                string outputPath = "InMemorySeriesChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
