// Title: Add merged group label rows and set chart data label position above columns using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add merged group label row before data rows | C# Aspose.Cells set chart data labels above columns | How to outline rows while keeping group header visible using Aspose.Cells | Apply bold style to merged cells for section headings in Excel with Aspose.Cells | Create column chart from grouped data rows using Aspose.Cells .NET
// Tags: merge cells for group header Aspose.Cells | outline rows with visible label rows Aspose.Cells | set chart data label position above Aspose.Cells | apply bold style to merged label row Aspose.Cells | create column chart from grouped data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsGroupLabelDemo
{
    // The example creates a workbook, inserts merged and bold‑styled label rows for two groups, outlines the corresponding data rows while keeping the label rows visible, builds a column chart that references only the data rows, shows values on the chart and positions the data labels above each column, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // ------------------------------------------------------------
                // 1. Populate sample data with two logical groups
                // ------------------------------------------------------------
                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Value");

                // Group A label (will act as a section heading)
                cells["A2"].PutValue("Group A");
                // Apply a distinct style to the label row
                Style labelStyle = workbook.CreateStyle();
                labelStyle.Font.IsBold = true;
                labelStyle.ForegroundColor = System.Drawing.Color.LightGray;
                labelStyle.Pattern = BackgroundType.Solid;
                cells["A2"].SetStyle(labelStyle);
                // Merge the label across three columns for visual clarity
                sheet.Cells.Merge(1, 0, 1, 3);

                // Data rows for Group A
                cells["A3"].PutValue("A");
                cells["B3"].PutValue("Apple");
                cells["C3"].PutValue(120);
                cells["A4"].PutValue("A");
                cells["B4"].PutValue("Apricot");
                cells["C4"].PutValue(80);
                cells["A5"].PutValue("A");
                cells["B5"].PutValue("Avocado");
                cells["C5"].PutValue(150);

                // Group B label
                cells["A6"].PutValue("Group B");
                cells["A6"].SetStyle(labelStyle);
                sheet.Cells.Merge(5, 0, 1, 3);

                // Data rows for Group B
                cells["A7"].PutValue("B");
                cells["B7"].PutValue("Banana");
                cells["C7"].PutValue(200);
                cells["A8"].PutValue("B");
                cells["B8"].PutValue("Blueberry");
                cells["C8"].PutValue(95);
                cells["A9"].PutValue("B");
                cells["B9"].PutValue("Blackberry");
                cells["C9"].PutValue(110);

                // ------------------------------------------------------------
                // 2. Outline (group) the data rows, leaving the label rows visible
                // ------------------------------------------------------------
                // Group rows 3-5 (Group A data)
                sheet.Cells.GroupRows(2, 4, true);
                // Group rows 7-9 (Group B data)
                sheet.Cells.GroupRows(6, 8, true);

                // ------------------------------------------------------------
                // 3. Create a chart that uses the data and demonstrate LabelPosition
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 11, 0, 26, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart (skip label rows)
                // Category axis will use the Item column (B) and values from column C
                chart.NSeries.Add("C3:C5,C7:C9", false);
                chart.NSeries.CategoryData = "B3:B5,B7:B9";

                // Show data labels and set their position
                DataLabels dataLabels = chart.NSeries[0].DataLabels;
                dataLabels.ShowValue = true;
                // Place the label *above* each column for clear visibility
                dataLabels.Position = LabelPositionType.Above;

                // Optional: give the chart a title
                chart.Title.Text = "Sales by Item (Grouped)";

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "GroupLabelDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
