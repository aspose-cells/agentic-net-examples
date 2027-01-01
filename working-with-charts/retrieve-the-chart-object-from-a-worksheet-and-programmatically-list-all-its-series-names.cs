// Title: How to retrieve a chart from an Excel worksheet and list all series names using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get chart series names from worksheet | list series names of an Excel chart using Aspose.Cells .NET | enumerate NSeries collection in Aspose.Cells chart object | retrieve first chart in worksheet and read series titles with Aspose.Cells | C# Aspose.Cells example to read chart series labels
// Tags: Aspose.Cells retrieve chart object C# | Aspose.Cells enumerate chart series .NET | Aspose.Cells NSeries collection access | Excel chart series names extraction Aspose.Cells | C# read chart series labels Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample loads (or creates) an Excel workbook, accesses the first worksheet, retrieves the first chart, obtains its NSeries collection, and iterates through each series to output the series Name (or a fallback label) to the console using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        // Path to the Excel file. Change as needed.
        string inputPath = "input.xlsx";

        Workbook workbook = null;

        try
        {
            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a sample workbook with a chart if the file does not exist.
                Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook with a chart.");

                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // Add a chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries.Add("C2:C4", true);
                chart.NSeries[1].Name = "Series 2";

                // Save the sample file for future runs
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error while loading or creating the workbook:");
            Console.WriteLine(ex.Message);
            return;
        }

        try
        {
            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure the worksheet actually contains charts
            if (worksheet.Charts.Count == 0)
            {
                Console.WriteLine("No charts found in the first worksheet.");
                return;
            }

            // Retrieve the first chart (or you could iterate all charts)
            Chart chartObj = worksheet.Charts[0];
            Console.WriteLine($"Chart found: Type = {chartObj.Type}, Name = {chartObj.Name}");

            // Access the series collection
            SeriesCollection seriesCollection = chartObj.NSeries;

            if (seriesCollection.Count == 0)
            {
                Console.WriteLine("The chart does not contain any data series.");
                return;
            }

            Console.WriteLine("Series names in the chart:");
            for (int i = 0; i < seriesCollection.Count; i++)
            {
                Series series = seriesCollection[i];
                // The Name property may be empty if not explicitly set; fallback to the formula range.
                string seriesName = !string.IsNullOrEmpty(series.Name) ? series.Name : $"Series {i + 1}";
                Console.WriteLine($"  [{i}] {seriesName}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
