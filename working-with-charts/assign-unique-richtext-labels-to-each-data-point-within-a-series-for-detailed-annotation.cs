// Title: How to assign custom rich‑text data labels to individual points in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set custom rich text label for each chart point | C# create column chart with per‑point formatted data labels using Aspose.Cells | apply bold blue and italic red formatting to chart data labels Aspose.Cells | Aspose.Cells example adding rich text data labels to column chart series | C# Aspose.Cells chart point label custom text and font styling
// Tags: Aspose.Cells chart point rich text label | C# column chart custom data labels | format chart data label characters Aspose.Cells | Excel chart per‑point label styling C# | save workbook with rich text chart labels Xlsx

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AssignRichTextLabels
{
    // The example creates a workbook, fills columns A and B with category names and numeric values, adds a column chart bound to that range, and forces chart calculation to generate points. It then iterates each ChartPoint, builds a label like "Item X – Value Y", hides the default label, assigns the custom text, and applies rich‑text formatting: the category part before the dash is bold and blue, the value part after the dash is italic and dark red. Finally, the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // 1. Populate sample data (Category / Value)
            // -------------------------------------------------
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            for (int i = 2; i <= 6; i++)
            {
                sheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                sheet.Cells[$"B{i}"].PutValue(i * 10); // arbitrary values
            }

            // -------------------------------------------------
            // 2. Add a Column chart
            // -------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the series
            chart.NSeries.Add("B2:B6", true);               // Y values
            chart.NSeries.CategoryData = "A2:A6";           // X categories

            // Ensure the chart is calculated so that points are created
            chart.Calculate();

            // -------------------------------------------------
            // 3. Assign a unique rich‑text label to each point
            // -------------------------------------------------
            Series series = chart.NSeries[0];
            ChartPointCollection points = series.Points;

            for (int i = 0; i < points.Count; i++)
            {
                ChartPoint point = points[i];

                // Build a custom label: "Item X – Value Y"
                string label = $"{sheet.Cells[$"A{i + 2}"].StringValue} – {point.YValue}";
                point.DataLabels.ShowValue = false;          // hide default value label
                point.DataLabels.Text = label;               // set our custom text

                // Apply rich‑text formatting:
                //   - Make the category part (before the dash) bold and blue
                //   - Make the value part (after the dash) italic and dark red
                int dashPos = label.IndexOf('–');
                if (dashPos > 0)
                {
                    // Category part
                    FontSetting categoryPart = point.DataLabels.Characters(0, dashPos - 1);
                    categoryPart.Font.IsBold = true;
                    categoryPart.Font.Color = Color.Blue;
                    categoryPart.Font.Size = 12;

                    // Value part (skip space after dash)
                    int valueStart = dashPos + 2;
                    FontSetting valuePart = point.DataLabels.Characters(valueStart, label.Length - valueStart);
                    valuePart.Font.IsItalic = true;
                    valuePart.Font.Color = Color.DarkRed;
                    valuePart.Font.Size = 11;
                }
                else
                {
                    // Fallback: format whole label if dash not found
                    FontSetting whole = point.DataLabels.Characters(0, label.Length);
                    whole.Font.Color = Color.Black;
                }
            }

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            string outFile = "ChartWithRichTextLabels.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outFile}");
        }
    }
}
