// Title: How to load an Excel workbook from a MemoryStream, customize chart axes, and export it as a byte array using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# load workbook from MemoryStream and modify chart axis titles | set custom major and minor units for a chart value axis after loading Excel from stream with Aspose.Cells | export a modified Excel workbook to a byte array in C# using Aspose.Cells | adjust chart axis minimum and maximum values programmatically in Aspose.Cells | C# example for updating category axis title of an in‑memory chart with Aspose.Cells
// Tags: Aspose.Cells load workbook from stream | Aspose.Cells modify chart axis titles | Aspose.Cells set chart value axis major unit | Aspose.Cells export workbook to byte array | Aspose.Cells chart axis range customization | Aspose.Cells column chart creation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates an in‑memory Excel workbook with sample data and a column chart, saves it to a MemoryStream, reloads the workbook from that stream, updates the chart's value and category axis titles, disables automatic major/minor units and sets custom major (20) and minor (5) units, defines explicit minimum (0) and maximum (200) values for the value axis, and finally saves the modified workbook to another MemoryStream and extracts the resulting byte array.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook with sample data and a chart (in memory)
            // ------------------------------------------------------------
            Workbook originalWorkbook = new Workbook();
            Worksheet sheet = originalWorkbook.Worksheets[0];

            // Populate sample data
            sheet.Cells["A1"].PutValue("Month");
            sheet.Cells["B1"].PutValue("Sales");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["B4"].PutValue(180);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
            chart.Title.Text = "Quarterly Sales";

            // ------------------------------------------------------------
            // 2. Save the workbook to a memory stream (simulating an input stream)
            // ------------------------------------------------------------
            using (MemoryStream inputStream = new MemoryStream())
            {
                originalWorkbook.Save(inputStream, SaveFormat.Xlsx);
                inputStream.Position = 0; // Reset for reading

                // ------------------------------------------------------------
                // 3. Load a new workbook from the stream
                // ------------------------------------------------------------
                Workbook loadedWorkbook = new Workbook(inputStream);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // Ensure there is at least one chart
                if (loadedSheet.Charts.Count == 0)
                {
                    Console.WriteLine("No chart found in the loaded workbook.");
                    return;
                }

                Chart loadedChart = loadedSheet.Charts[0];

                // ------------------------------------------------------------
                // 4. Modify chart axes
                // ------------------------------------------------------------
                // Set titles for axes
                loadedChart.ValueAxis.Title.Text = "Sales (Units)";
                loadedChart.CategoryAxis.Title.Text = "Month";

                // Disable automatic major/minor units and set custom values
                loadedChart.ValueAxis.IsAutomaticMajorUnit = false;
                loadedChart.ValueAxis.MajorUnit = 20; // e.g., every 20 units

                loadedChart.ValueAxis.IsAutomaticMinorUnit = false;
                loadedChart.ValueAxis.MinorUnit = 5; // e.g., every 5 units

                // Optionally, adjust axis range
                loadedChart.ValueAxis.IsAutomaticMinValue = false;
                loadedChart.ValueAxis.MinValue = 0;
                loadedChart.ValueAxis.IsAutomaticMaxValue = false;
                loadedChart.ValueAxis.MaxValue = 200;

                // ------------------------------------------------------------
                // 5. Save the modified workbook back to a byte array
                // ------------------------------------------------------------
                using (MemoryStream outputStream = new MemoryStream())
                {
                    loadedWorkbook.Save(outputStream, SaveFormat.Xlsx);
                    byte[] workbookBytes = outputStream.ToArray();

                    Console.WriteLine($"Workbook successfully processed. Output byte array length: {workbookBytes.Length}");
                    // For demonstration, you could write the bytes to a file:
                    // File.WriteAllBytes("ModifiedWorkbook.xlsx", workbookBytes);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
