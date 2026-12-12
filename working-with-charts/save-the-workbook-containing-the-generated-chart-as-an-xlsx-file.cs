// Title: Save an Excel workbook that contains a generated column chart as an XLSX file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# save workbook with chart to XLSX | Create column chart and export Excel file using Aspose.Cells .NET | How to write an XLSX file that includes a chart with Aspose.Cells | C# code to generate Excel column chart and save as .xlsx using Aspose.Cells | Saving generated chart workbook as XLSX with Aspose.Cells for .NET
// Tags: Aspose.Cells chart workbook export | C# column chart creation Aspose.Cells | Save Excel file with embedded chart Aspose.Cells | Workbook.Save XLSX format Aspose.Cells .NET | NSeries data range setup Aspose.Cells C# | Aspose.Cells chart title configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, populates sample data, adds a column chart linked to that data, and saves the workbook as 'GeneratedChart.xlsx' in XLSX format using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", false);          // Values range
            chart.NSeries.CategoryData = "A2:A4";       // Categories range
            chart.Title.Text = "Sample Column Chart";

            // Save the workbook containing the generated chart as an XLSX file
            string outputPath = "GeneratedChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
