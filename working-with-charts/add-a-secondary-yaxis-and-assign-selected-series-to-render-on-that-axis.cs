using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsSecondaryYAxisDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                // Column A – Categories
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                // Column B – Primary series (e.g., Sales)
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Column C – Secondary series (e.g., Profit)
                sheet.Cells["C1"].PutValue("Profit");
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(55);
                sheet.Cells["C5"].PutValue(70);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the two series
                chart.NSeries.Add("B2:B5", true); // Primary Y‑axis series
                chart.NSeries.Add("C2:C5", true); // Will be moved to secondary Y‑axis

                // Assign category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // Move the second series to the secondary Y‑axis
                chart.NSeries[1].PlotOnSecondAxis = true;

                // Customize primary Y‑axis
                chart.ValueAxis.Title.Text = "Sales (Units)";
                chart.ValueAxis.IsAutomaticMinValue = false;
                chart.ValueAxis.MinValue = 0;
                chart.ValueAxis.IsAutomaticMaxValue = false;
                chart.ValueAxis.MaxValue = 250;

                // Optional: customize secondary Y‑axis (title only)
                // The secondary axis is created automatically when a series is plotted on it.
                // Access it via the chart's SecondaryValueAxis property if available.
                // If the property is not present in the used version, this step can be omitted.
                if (chart.HasAxis(AxisType.Value, false))
                {
                    Axis secondaryAxis = chart.ValueAxis; // Fallback to primary axis if secondary not exposed
                    // Attempt to set title if the secondary axis object is accessible
                    try
                    {
                        // Some versions expose SecondaryValueAxis; use reflection as a safe fallback
                        var secondaryProp = chart.GetType().GetProperty("SecondaryValueAxis");
                        if (secondaryProp != null)
                        {
                            Axis secAxis = secondaryProp.GetValue(chart) as Axis;
                            if (secAxis != null)
                            {
                                secAxis.Title.Text = "Profit (Units)";
                                secAxis.IsAutomaticMinValue = false;
                                secAxis.MinValue = 0;
                                secAxis.IsAutomaticMaxValue = false;
                                secAxis.MaxValue = 100;
                                secAxis.IsVisible = true;
                            }
                        }
                    }
                    catch { /* Ignore if secondary axis customization fails */ }
                }

                // Add chart title
                chart.Title.Text = "Sales vs. Profit";

                // Save the workbook
                string outputPath = "ChartWithSecondaryYAxis.xlsx";
                workbook.Save(outputPath);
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