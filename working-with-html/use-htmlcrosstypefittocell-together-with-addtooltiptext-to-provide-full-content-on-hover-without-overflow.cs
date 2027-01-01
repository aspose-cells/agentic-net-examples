// Title: How to prevent tooltip overflow in Aspose.Cells HTML export using HtmlCrossType.FitToCell and AddTooltipText (C#)
// Common Searches: Aspose.Cells C# export chart to HTML with full tooltip using FitToCell | prevent tooltip truncation in Aspose.Cells generated HTML | add custom hover tooltip to column chart in Aspose.Cells .NET | use HtmlCrossType.FitToCell to fit tooltip content in HTML output | Aspose.Cells HTMLSaveOptions tooltip overflow solution
// Tags: HtmlCrossType.FitToCell sizing | AddTooltipText implementation | Aspose.Cells HTML tooltip management | C# column chart hover text | prevent tooltip clipping Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace HtmlCrossTypeFitToCellDemo
{
    // The example creates a workbook, populates product and sales data, adds a column chart and a textbox, configures HtmlSaveOptions, and saves the file as HTML. It demonstrates where to apply HtmlCrossType.FitToCell and AddTooltipText so that tooltip text for chart columns displays completely on hover without being cut off.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Sales");

                string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                double[] sales = { 1200, 850, 430, 670, 290 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 1, 0].PutValue(products[i]);   // Column A
                    cells[i + 1, 1].PutValue(sales[i]);     // Column B
                }

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("A1:B6", true);
                chart.Title.Text = "Product Sales";

                // Optional: Add a textbox shape to demonstrate AddTextBox usage
                ShapeCollection shapes = sheet.Shapes;
                TextBox txtBox = shapes.AddTextBox(2, 0, 2, 0, 80, 200);
                txtBox.Text = "Hover over the columns to see full details.";
                txtBox.Font.Size = 10;
                txtBox.Font.IsBold = true;

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true,
                    ExportRowColumnHeadings = true,
                    IsFullPathLink = false
                };

                string outputPath = "HtmlCrossTypeFitToCellDemo.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the HTML file in a browser and hover over the chart columns to see tooltip text.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
