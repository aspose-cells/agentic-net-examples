// Title: Insert a 3‑D column chart into an Excel worksheet with Aspose.Cells for .NET (C#)
// Common Searches: C# code to add a 3D column chart to an Excel file using Aspose.Cells | Aspose.Cells example for creating a three dimensional column chart in .NET | How to set series data and category axis for a 3D column chart with Aspose.Cells | Saving an Excel workbook containing a 3D column chart as XLSX in C# | Aspose.Cells chart title customization for 3D column charts in .NET
// Tags: Aspose.Cells insert 3D column chart | C# Aspose.Cells chart series data range | Aspose.Cells set chart title | Aspose.Cells define category axis labels | Aspose.Cells save workbook as xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a new workbook, populates it with category and series data, inserts a three‑dimensional column chart covering cells F6 to K26, assigns a title, adds three data series linked to columns B‑D, sets the X‑axis categories from column A, and saves the file as "ThreeDColumnChart.xlsx" using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // -------------------------------------------------
            // Populate sample data for the 3‑D column chart
            // -------------------------------------------------
            // Header row
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series1");
            sheet.Cells["C1"].PutValue("Series2");
            sheet.Cells["D1"].PutValue("Series3");

            // Sample data
            string[] categories = { "Q1", "Q2", "Q3", "Q4" };
            int[] series1 = { 10, 20, 30, 40 };
            int[] series2 = { 15, 25, 35, 45 };
            int[] series3 = { 12, 22, 32, 42 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (index 1)
                sheet.Cells[row, 0].PutValue(categories[i]); // Column A
                sheet.Cells[row, 1].PutValue(series1[i]);   // Column B
                sheet.Cells[row, 2].PutValue(series2[i]);   // Column C
                sheet.Cells[row, 3].PutValue(series3[i]);   // Column D
            }

            // -------------------------------------------------
            // Insert a three‑dimensional column chart
            // -------------------------------------------------
            // Parameters: chart type, upper‑left row, upper‑left column,
            // lower‑right row, lower‑right column (in cell units)
            int chartIndex = sheet.Charts.Add(ChartType.Column3D, 5, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set a descriptive title
            chart.Title.Text = "3D Column Chart Example";

            // Add three series – each series corresponds to a column of values
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries[0].Name = "Series1";

            chart.NSeries.Add("C2:C5", true);
            chart.NSeries[1].Name = "Series2";

            chart.NSeries.Add("D2:D5", true);
            chart.NSeries[2].Name = "Series3";

            // Define the category (X‑axis) labels
            chart.NSeries.CategoryData = "A2:A5";

            // Note: RotationX and RotationY properties are not available in this version.
            // The chart will display with default 3‑D view angles.

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outputPath = "ThreeDColumnChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
