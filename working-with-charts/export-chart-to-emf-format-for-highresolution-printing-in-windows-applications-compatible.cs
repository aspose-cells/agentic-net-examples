using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ExportChartToEmfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                worksheet.Cells["A2"].PutValue("Fruits");
                worksheet.Cells["B2"].PutValue(50);
                worksheet.Cells["A3"].PutValue("Vegetables");
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["A4"].PutValue("Grains");
                worksheet.Cells["B4"].PutValue(20);

                // 3. Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories
                chart.Title.Text = "Product Sales Distribution";

                // Optional: customize chart appearance
                chart.ShowLegend = true;
                chart.Legend.Position = LegendPositionType.Bottom;

                // 4. Export the chart to an EMF file (high‑resolution)
                string emfPath = Path.Combine(Environment.CurrentDirectory, "ChartOutput.emf");

                // Ensure the output directory exists
                string emfDir = Path.GetDirectoryName(emfPath);
                if (!Directory.Exists(emfDir))
                {
                    Directory.CreateDirectory(emfDir);
                }

                // Correct parameter order: file name first, then image type
                chart.ToImage(emfPath, ImageType.Emf);

                Console.WriteLine($"Chart successfully exported to EMF format at: {emfPath}");

                // 5. (Optional) Save the workbook for reference
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "ChartWorkbook.xlsx");
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved at: {workbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}