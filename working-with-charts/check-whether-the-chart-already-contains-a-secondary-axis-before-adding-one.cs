// Title: Detect existing secondary value axis and add one to an Aspose.Cells column chart in C# only when needed
// Common Searches: C# Aspose.Cells check if chart already has a secondary axis before adding | how to conditionally enable secondary value axis in Aspose.Cells chart | Aspose.Cells chart.HasAxis method usage for secondary axis detection | plot second series on secondary axis in Aspose.Cells only if axis missing | add and configure secondary value axis in Aspose.Cells column chart programmatically
// Tags: chart.HasAxis secondary axis detection Aspose.Cells | conditional secondary axis addition C# | plot series on second value axis Aspose.Cells | customize secondary value axis properties .NET | column chart secondary axis configuration Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartSecondaryAxisDemo
{
    // The example creates a workbook with category, revenue, and units‑sold data, adds a column chart, checks whether a secondary value axis already exists using chart.HasAxis, and if not, enables PlotOnSecondAxis for the second series, customizes the secondary axis (title, min/max values, major unit, font), then saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data
            // Column A – Categories
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Jan");
            sheet.Cells["A3"].PutValue("Feb");
            sheet.Cells["A4"].PutValue("Mar");

            // Column B – Primary series values
            sheet.Cells["B1"].PutValue("Revenue");
            sheet.Cells["B2"].PutValue(12000);
            sheet.Cells["B3"].PutValue(15000);
            sheet.Cells["B4"].PutValue(18000);

            // Column C – Secondary series values (different scale)
            sheet.Cells["C1"].PutValue("Units Sold");
            sheet.Cells["C2"].PutValue(300);
            sheet.Cells["C3"].PutValue(450);
            sheet.Cells["C4"].PutValue(600);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add the primary series (Revenue)
            chart.NSeries.Add("B2:B4", true);
            // Add the secondary series (Units Sold)
            chart.NSeries.Add("C2:C4", true);
            // Set the category (X) axis data
            chart.NSeries.CategoryData = "A2:A4";

            // Check whether a secondary value axis already exists
            bool hasSecondaryValueAxis = chart.HasAxis(AxisType.Value, false);
            Console.WriteLine($"Secondary value axis present before modification: {hasSecondaryValueAxis}");

            if (!hasSecondaryValueAxis)
            {
                // Enable the secondary axis for the second series
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Optionally customize the secondary axis appearance
                Axis secondaryAxis = chart.SecondValueAxis;
                secondaryAxis.Title.Text = "Units Sold";
                secondaryAxis.IsAutomaticMinValue = false;
                secondaryAxis.MinValue = 0;
                secondaryAxis.IsAutomaticMaxValue = false;
                secondaryAxis.MaxValue = 800;
                secondaryAxis.MajorUnit = 200;
                secondaryAxis.Title.Font.Size = 10;
                secondaryAxis.Title.Font.IsBold = true;

                Console.WriteLine("Secondary value axis has been added and configured.");
            }
            else
            {
                Console.WriteLine("Chart already contains a secondary value axis; no changes made.");
            }

            // Save the workbook
            string outputPath = "ChartWithSecondaryAxis.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
