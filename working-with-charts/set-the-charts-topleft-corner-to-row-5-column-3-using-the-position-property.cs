// Title: Set a column chart’s top‑left corner to row 5, column 3 using Aspose.Cells Position parameters in C#
// Common Searches: Aspose.Cells C# set chart top left cell to row 5 column 3 | How to position a column chart at a specific cell in an Excel file with Aspose.Cells | C# Aspose.Cells chart placement using row and column indices | Move Excel chart to cell C5 using Aspose.Cells Position property | Add column chart at row 5 column 3 in Aspose.Cells .NET example
// Tags: Aspose.Cells chart position by row column | C# set chart top left cell Aspose.Cells | column chart placement Aspose.Cells .NET | Excel chart location using Position property | Aspose.Cells chart anchoring to cell coordinates

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a new workbook, fills cells A1:B4 with sample data, adds a column chart whose upper‑left corner is anchored at row 5, column 3 (cells C5 to T20), assigns the data series and category range, and saves the workbook as ChartPositionDemo.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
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

            // Add a column chart with the top‑left corner at row 5, column 3
            // (bottomRow and rightColumn are set to reasonable values)
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 3, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";     // Categories

            // Save the workbook
            string outputPath = "ChartPositionDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Chart positioned at row 5, column 3 and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
