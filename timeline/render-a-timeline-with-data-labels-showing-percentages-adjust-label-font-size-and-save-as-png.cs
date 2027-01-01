using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace TimelineChartRender
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                //    Column A : Phase (category)
                //    Column B : Date (timeline axis)
                //    Column C : Value (numeric data)
                sheet.Cells["A1"].PutValue("Phase");
                sheet.Cells["B1"].PutValue("Date");
                sheet.Cells["C1"].PutValue("Value");

                string[] phases = { "Planning", "Design", "Development", "Testing", "Deployment", "Maintenance" };
                DateTime startDate = new DateTime(2023, 1, 1);
                Random rnd = new Random();

                for (int i = 0; i < phases.Length; i++)
                {
                    int row = i + 2; // data starts at row 2
                    sheet.Cells[$"A{row}"].PutValue(phases[i]);
                    sheet.Cells[$"B{row}"].PutValue(startDate.AddMonths(i * 2));
                    sheet.Cells[$"C{row}"].PutValue(rnd.Next(50, 150));
                }

                // 3. Add a line chart (used as a timeline substitute)
                int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 20, 10);
                Chart timelineChart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                //    Values from column C, dates from column B, categories from column A
                timelineChart.NSeries.Add("C2:C7", true);          // Values
                timelineChart.NSeries[0].XValues = "B2:B7";       // Dates (X‑axis)
                timelineChart.NSeries.CategoryData = "A2:A7";     // Categories (labels)

                // 5. Configure Data Labels to show percentages and adjust font size
                DataLabels dataLabels = timelineChart.NSeries[0].DataLabels;
                dataLabels.ShowPercentage = true;          // Show percentage values
                dataLabels.ShowValue = false;              // Hide raw values
                dataLabels.Position = LabelPositionType.InsideEnd;
                dataLabels.Font.Size = 12;
                dataLabels.Font.Color = Color.DarkBlue;
                dataLabels.AutoScaleFont = false;

                // 6. Optional: Adjust chart title and legend
                timelineChart.Title.Text = "Project Timeline Overview";
                timelineChart.Title.Font.Size = 14;
                timelineChart.Legend.Position = LegendPositionType.Bottom;

                // 7. Save the workbook (useful for verification)
                string workbookPath = "TimelineChart.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {workbookPath}");

                // 8. Render the worksheet (first page) to a PNG image
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    // One page per sheet ensures the whole sheet fits into the image
                    OnePagePerSheet = true
                };

                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                string imagePath = "TimelineChart.png";

                // Render page 0 (the only page because of OnePagePerSheet)
                sheetRender.ToImage(0, imagePath);
                Console.WriteLine($"Chart rendered and saved as PNG to {imagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}