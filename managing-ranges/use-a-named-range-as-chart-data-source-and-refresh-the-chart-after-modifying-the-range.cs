// Title: Create a column chart using named ranges and refresh it after updating data with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# bind column chart to a named range | update chart data source after modifying cells in Aspose.Cells | programmatically refresh chart title in Aspose.Cells .NET | use NSeries with named range in Aspose.Cells C# example | save workbook with updated chart after changing named range values Aspose.Cells
// Tags: named range chart data source Aspose.Cells | refresh chart after cell update Aspose.Cells | Aspose.Cells NSeries named range | Aspose.Cells chart title update C# | Aspose.Cells workbook save updated chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace NamedRangeChartDemo
{
    // The sample creates a workbook, defines named ranges for sales values and categories, adds a column chart bound to those ranges, saves the initial file, updates the sales data, changes the chart title, and saves a second workbook where the chart reflects the modified data.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // public Workbook()
                Worksheet worksheet = workbook.Worksheets[0];           // Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;                         // public Cells Cells { get; }

                // -----------------------------------------------------------------
                // 2. Populate sample data.
                //    Column A : Categories
                //    Column B : Sales values
                // -----------------------------------------------------------------
                string[] categories = { "Fruits", "Vegetables", "Grains", "Beverages" };
                double[] sales = { 50, 30, 20, 40 };

                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Sales");

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]);   // A2, A3, ...
                    cells[i + 2, 1].PutValue(sales[i]);       // B2, B3, ...
                }

                // -----------------------------------------------------------------
                // 3. Define named ranges for the data and the categories.
                //    Named range syntax: =SheetName!$Column$StartRow:$Column$EndRow
                // -----------------------------------------------------------------
                // Add a named range for the sales values (B2:B5)
                int salesRangeIdx = workbook.Worksheets.Names.Add("SalesData");
                Name salesRange = workbook.Worksheets.Names[salesRangeIdx];
                salesRange.RefersTo = "=Sheet1!$B$2:$B$5";

                // Add a named range for the categories (A2:A5)
                int catRangeIdx = workbook.Worksheets.Names.Add("Categories");
                Name catRange = workbook.Worksheets.Names[catRangeIdx];
                catRange.RefersTo = "=Sheet1!$A$2:$A$5";

                // -----------------------------------------------------------------
                // 4. Add a chart and bind it to the named ranges.
                // -----------------------------------------------------------------
                // Add a Column chart positioned at rows 7-20 and columns 0-7
                int chartIdx = worksheet.Charts.Add(ChartType.Column, 7, 0, 20, 7);
                Chart chart = worksheet.Charts[chartIdx]; // public Chart Chart { get; }

                // Use the named ranges as the data source.
                // The first parameter of NSeries.Add is the values range.
                // The second parameter (true) indicates that the series is plotted by columns.
                chart.NSeries.Add("=SalesData", true);
                chart.NSeries.CategoryData = "=Categories";

                // Optional: give the chart a title.
                chart.Title.Text = "Product Sales (Initial)";

                // -----------------------------------------------------------------
                // 5. Save the workbook with the initial chart.
                // -----------------------------------------------------------------
                string initialFile = "NamedRangeChart_Initial.xlsx";
                workbook.Save(initialFile, SaveFormat.Xlsx);
                Console.WriteLine($"Initial workbook saved as '{initialFile}'.");

                // -----------------------------------------------------------------
                // 6. Modify the data in the named range.
                // -----------------------------------------------------------------
                // New sales values
                double[] newSales = { 70, 45, 35, 55 };
                for (int i = 0; i < newSales.Length; i++)
                {
                    // B2, B3, B4, B5
                    cells[i + 2, 1].PutValue(newSales[i]);
                }

                // -----------------------------------------------------------------
                // 7. Update the chart title to indicate that data has changed.
                // -----------------------------------------------------------------
                chart.Title.Text = "Product Sales (Updated)";

                // -----------------------------------------------------------------
                // 8. Save the workbook after the data change.
                // -----------------------------------------------------------------
                string updatedFile = "NamedRangeChart_Updated.xlsx";
                workbook.Save(updatedFile, SaveFormat.Xlsx);
                Console.WriteLine($"Updated workbook saved as '{updatedFile}'.");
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
