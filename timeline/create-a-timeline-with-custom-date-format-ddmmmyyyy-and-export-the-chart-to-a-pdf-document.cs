using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;
using Aspose.Cells.Timelines;

namespace TimelineToPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for output files
            string workbookPath = Path.Combine(Environment.CurrentDirectory, "TimelineDemo.xlsx");
            string pdfPath = Path.Combine(Environment.CurrentDirectory, "TimelineDemo.pdf");

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and get the first sheet
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -------------------------------------------------
                // 2. Populate sample data (Ship Date and Sales)
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Ship Date");
                sheet.Cells["B1"].PutValue("Sales");

                DateTime[] dates = new DateTime[]
                {
                    new DateTime(2023, 1, 5),
                    new DateTime(2023, 1, 12),
                    new DateTime(2023, 2, 3),
                    new DateTime(2023, 2, 20),
                    new DateTime(2023, 3, 8)
                };
                double[] sales = new double[] { 1500, 2300, 1800, 2100, 2600 };

                for (int i = 0; i < dates.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(dates[i]); // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]); // Column B
                }

                // -------------------------------------------------
                // 3. Create a Pivot Table based on the data
                // -------------------------------------------------
                int pivotIdx = sheet.PivotTables.Add("A1:B" + (dates.Length + 1), "D3", "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIdx];
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Ship Date");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -------------------------------------------------
                // 4. Add a Timeline control for the "Ship Date" field
                // -------------------------------------------------
                // Add returns the index of the newly created timeline
                int timelineIdx = sheet.Timelines.Add(pivotTable, 6, 2, "Ship Date"); // G3 (col 6, row 2)
                Timeline timeline = sheet.Timelines[timelineIdx];
                // Note: Timeline does not expose a DateFormat property; it uses the default format.

                // -------------------------------------------------
                // 5. Create a Chart based on the original data range
                // -------------------------------------------------
                int chartIdx = sheet.Charts.Add(ChartType.Column, 15, 0, 30, 15);
                Chart chart = sheet.Charts[chartIdx];
                chart.Title.Text = "Sales by Ship Date";

                // Use the original data range for the chart
                chart.NSeries.Add("B2:B6", true);
                chart.NSeries.CategoryData = "A2:A6";

                // -------------------------------------------------
                // 6. Save the workbook as PDF with desired options
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(pdfPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save files
                workbook.Save(pdfPath, pdfOptions);
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                Console.WriteLine("Workbook saved to: " + workbookPath);
                Console.WriteLine("PDF exported to: " + pdfPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine("StackTrace: " + ex.StackTrace);
            }
        }
    }
}