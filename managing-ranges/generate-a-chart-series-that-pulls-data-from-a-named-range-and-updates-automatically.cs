// Title: Generate an Excel column chart linked to named ranges that refresh automatically with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# bind chart series to a named range and auto refresh | how to create a dynamic column chart using named ranges in Aspose.Cells .NET | update Excel chart automatically after modifying data with Aspose.Cells C# | using NSeries.Add with named range formula in Aspose.Cells | define named ranges for chart categories and values in Aspose.Cells C#
// Tags: named range chart data binding Aspose.Cells | auto refresh Excel chart on data change .NET | NSeries.Add named range support | chart source from defined names C# | dynamic column chart using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartNamedRangeDemo
{
    // The sample creates a new workbook, adds a worksheet named DataSheet, populates month and sales data, defines two named ranges (Category for months and SalesData for sales), inserts a column chart, binds the chart series to the named ranges using fully qualified formulas, modifies some sales values to demonstrate automatic chart refresh, recalculates formulas, and saves the workbook as ChartWithNamedRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // 2. Populate sample data.
                // Header row
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");

                // Data rows
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May" };
                double[] sales = { 1200, 1500, 1800, 1600, 2000 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]);   // Column B
                }

                // 3. Define named ranges for the category (months) and values (sales).
                // Named range for categories (A2:A6)
                int catNameIdx = workbook.Worksheets.Names.Add("Category");
                Name catName = workbook.Worksheets.Names[catNameIdx];
                catName.RefersTo = "=DataSheet!$A$2:$A$6";

                // Named range for values (B2:B6)
                int valNameIdx = workbook.Worksheets.Names.Add("SalesData");
                Name valName = workbook.Worksheets.Names[valNameIdx];
                valName.RefersTo = "=DataSheet!$B$2:$B$6";

                // 4. Add a chart to the worksheet.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales (Named Range)";

                // 5. Bind the chart series to the named ranges.
                // The NSeries.Add method expects a formula string.
                // Use the fully qualified name with sheet reference.
                chart.NSeries.Add("=DataSheet!SalesData", true);
                chart.NSeries.CategoryData = "=DataSheet!Category";

                // 6. Demonstrate that the chart updates automatically.
                // Change some data after the chart has been created.
                sheet.Cells["B3"].PutValue(2500); // Update Feb sales
                sheet.Cells["B5"].PutValue(3000); // Update Apr sales

                // Recalculate formulas (not strictly required for chart data,
                // but good practice if any formulas exist).
                workbook.CalculateFormula();

                // 7. Save the workbook.
                string outputPath = "ChartWithNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel to verify that the chart reflects the updated sales values.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with a named range:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
