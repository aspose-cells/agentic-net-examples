// Title: Load an Excel workbook from a MemoryStream, change a chart title (acting as subtitle) and write the updated workbook to a new MemoryStream with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells example loading Excel from MemoryStream and editing chart title | how to update chart subtitle in an in‑memory workbook using Aspose.Cells | save modified Excel workbook to another MemoryStream without creating a file Aspose.Cells | Aspose.Cells chart title modification after workbook is loaded from stream | work with Excel charts in memory using Aspose.Cells .NET API
// Tags: Aspose.Cells read workbook via MemoryStream | Aspose.Cells edit chart title programmatically | Aspose.Cells write workbook to MemoryStream | Excel chart subtitle handling C# | in‑memory Excel manipulation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartSubtitleDemo
{
    // The sample creates an Excel workbook with a column chart, saves it to a MemoryStream, reloads the workbook from that stream, updates the chart's title to act as a subtitle, and then saves the modified workbook to a new MemoryStream, all using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Step 1: Create a sample workbook with a chart
                Workbook initialWorkbook = new Workbook();
                Worksheet sheet = initialWorkbook.Worksheets[0];

                // Populate data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Set initial title (Aspose.Cells versions prior to 23.9 do not expose a Subtitle property)
                chart.Title.Text = "Fruit Sales - Initial subtitle";

                // Save the workbook to a memory stream (source stream)
                using (MemoryStream sourceStream = new MemoryStream())
                {
                    initialWorkbook.Save(sourceStream, SaveFormat.Xlsx);
                    Console.WriteLine($"Initial workbook saved to source stream (Length = {sourceStream.Length} bytes).");

                    // Reset stream position for reading
                    sourceStream.Position = 0;

                    // Step 2: Load the workbook from the memory stream
                    Workbook loadedWorkbook = new Workbook(sourceStream);
                    Console.WriteLine("Workbook successfully loaded from source stream.");

                    // Step 3: Modify the chart title to simulate subtitle change
                    Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
                    if (loadedSheet.Charts.Count == 0)
                    {
                        Console.WriteLine("No charts found in the loaded workbook.");
                        return;
                    }

                    Chart loadedChart = loadedSheet.Charts[0];
                    // Update the title text to include a new "subtitle"
                    loadedChart.Title.Text = "Fruit Sales - Updated subtitle via memory stream";
                    Console.WriteLine("Chart title (acting as subtitle) updated successfully.");

                    // Step 4: Save the modified workbook to a new memory stream
                    using (MemoryStream resultStream = new MemoryStream())
                    {
                        loadedWorkbook.Save(resultStream, SaveFormat.Xlsx);
                        Console.WriteLine($"Modified workbook saved to result stream (Length = {resultStream.Length} bytes).");
                    }
                }

                Console.WriteLine("Process completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
