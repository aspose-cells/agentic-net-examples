// Title: Enable automatic scaling of the secondary value axis in an Aspose.Cells chart using C#
// Common Searches: Aspose.Cells C# enable automatic scaling for secondary chart axis | How to set secondary Y-axis to auto min and max in Aspose.Cells | C# Aspose.Cells chart secondary value axis auto range example | Automatic scaling of secondary axis in Aspose.Cells column chart | Aspose.Cells chart.Calculate to apply secondary axis auto scaling C#
// Tags: secondary axis automatic scaling Aspose.Cells | chart secondary value axis auto min max C# | Aspose.Cells chart axis auto range calculation | enable auto scaling for secondary Y axis C# | Aspose.Cells chart automatic axis limits

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Creates a workbook with month, sales, and profit data, adds a column chart, plots profit on the secondary Y-axis, enables automatic minimum and maximum values for both primary and secondary value axes, forces chart calculation, and saves the file as AutomaticScalingSecondaryAxis.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data
            worksheet.Cells["A1"].PutValue("Month");
            worksheet.Cells["A2"].PutValue("Jan");
            worksheet.Cells["A3"].PutValue("Feb");
            worksheet.Cells["A4"].PutValue("Mar");

            worksheet.Cells["B1"].PutValue("Sales");
            worksheet.Cells["B2"].PutValue(200);
            worksheet.Cells["B3"].PutValue(300);
            worksheet.Cells["B4"].PutValue(250);

            worksheet.Cells["C1"].PutValue("Profit");
            worksheet.Cells["C2"].PutValue(20);
            worksheet.Cells["C3"].PutValue(50);
            worksheet.Cells["C4"].PutValue(30);

            // Add a column chart
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = worksheet.Charts[chartIndex];

            // Add two series: Sales (primary axis) and Profit (secondary axis)
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries[0].Name = "Sales";

            chart.NSeries.Add("C2:C4", true);
            chart.NSeries[1].Name = "Profit";
            chart.NSeries[1].PlotOnSecondAxis = true; // Plot profit on secondary Y axis

            // Set category (X) axis data
            chart.NSeries.CategoryData = "A2:A4";

            // Enable automatic scaling for the secondary value axis
            Axis secondaryValueAxis = chart.SecondValueAxis;
            secondaryValueAxis.IsAutomaticMinValue = true;
            secondaryValueAxis.IsAutomaticMaxValue = true;

            // (Optional) Ensure primary axis also uses automatic scaling
            chart.ValueAxis.IsAutomaticMinValue = true;
            chart.ValueAxis.IsAutomaticMaxValue = true;

            // Force chart calculation so that automatic scaling is applied
            chart.Calculate();

            // Save the workbook
            string outputPath = "AutomaticScalingSecondaryAxis.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
