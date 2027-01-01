// Title: Color Gantt chart bars by task priority using a custom palette in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set Gantt bar color based on priority column | apply custom workbook palette to stacked bar chart points in Aspose.Cells .NET | change Gantt task bar colors dynamically using priority values with Aspose.Cells | C# example mapping priority levels to chart point colors in Excel file | use ChangePalette method to color Gantt chart series via Aspose.Cells
// Tags: priority color mapping using ChangePalette Aspose.Cells | Gantt chart bar color customization .NET | programmatic chart point color setting C# | Excel workbook palette modification Aspose.Cells | dynamic bar coloring based on data values

using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace GanttChartWithCustomPalette
{
    // The sample creates a workbook, fills it with tasks that include a priority field, inserts a stacked bar chart to represent a Gantt schedule, defines custom palette entries for High, Medium, and Low priorities, and then assigns each task bar the corresponding palette color by setting the chart point's ForegroundColor. It adjusts chart axes, calculates formulas, and saves the result as an XLSX file.
    class Program
    {
        // Mapping of priority levels to custom palette indices
        private static readonly Dictionary<string, int> PriorityPaletteIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            { "High",   0 },   // Red
            { "Medium", 1 },   // Orange
            { "Low",    2 }    // Green
        };

        // Mapping of priority levels to actual colors (will be stored in the palette)
        private static readonly Dictionary<string, Color> PriorityColors = new Dictionary<string, Color>(StringComparer.OrdinalIgnoreCase)
        {
            { "High",   Color.FromArgb(255, 200, 0, 0) },   // Dark Red
            { "Medium", Color.FromArgb(255, 255, 165, 0) }, // Orange
            { "Low",    Color.FromArgb(255, 34, 139, 34) }  // Forest Green
        };

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Tasks";

                // 2. Populate sample task data
                // Columns: A - Task Name, B - Start Date, C - End Date, D - Priority, E - Duration (calculated)
                string[,] tasks = new string[,]
                {
                    { "Task A", "2024-01-01", "2024-01-05", "High" },
                    { "Task B", "2024-01-03", "2024-01-10", "Medium" },
                    { "Task C", "2024-01-06", "2024-01-12", "Low" },
                    { "Task D", "2024-01-08", "2024-01-15", "High" },
                    { "Task E", "2024-01-11", "2024-01-20", "Low" }
                };

                int rows = tasks.GetLength(0);
                for (int i = 0; i < rows; i++)
                {
                    int row = i + 1; // Excel rows are 1‑based
                    sheet.Cells[row, 0].PutValue(tasks[i, 0]); // Task Name
                    sheet.Cells[row, 1].PutValue(DateTime.Parse(tasks[i, 1])); // Start Date
                    sheet.Cells[row, 2].PutValue(DateTime.Parse(tasks[i, 2])); // End Date
                    sheet.Cells[row, 3].PutValue(tasks[i, 3]); // Priority

                    // Duration = End - Start (in days)
                    sheet.Cells[row, 4].Formula = $"=C{row}-B{row}";
                }

                // Set column headers
                sheet.Cells[0, 0].PutValue("Task");
                sheet.Cells[0, 1].PutValue("Start");
                sheet.Cells[0, 2].PutValue("End");
                sheet.Cells[0, 3].PutValue("Priority");
                sheet.Cells[0, 4].PutValue("Duration");

                // Format date columns
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14; // Short date
                sheet.Cells.CreateRange($"B2:C{rows + 1}").ApplyStyle(dateStyle, new StyleFlag { All = true });

                // 3. Insert a stacked bar chart (Gantt style)
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 1, 6, 20, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Project Schedule (Gantt)";
                chart.Legend.Position = LegendPositionType.Bottom;

                // Series 0 – Start (invisible)
                chart.NSeries.Add($"B2:B{rows + 1}", true);
                // Series 1 – Duration (colored)
                chart.NSeries.Add($"E2:E{rows + 1}", true);
                chart.NSeries.CategoryData = $"A2:A{rows + 1}";

                // Hide the start series (make it transparent)
                Series startSeries = chart.NSeries[0];
                startSeries.Area.ForegroundColor = Color.Transparent;
                startSeries.Border.IsVisible = false;

                // 4. Prepare custom palette entries for priority colors
                foreach (var kvp in PriorityColors)
                {
                    int index = PriorityPaletteIndex[kvp.Key];
                    workbook.ChangePalette(kvp.Value, index);
                }

                // 5. Apply colors to each task bar based on priority
                Series durationSeries = chart.NSeries[1];
                for (int i = 0; i < rows; i++)
                {
                    // Read priority from the worksheet
                    string priority = sheet.Cells[i + 1, 3].StringValue.Trim();
                    if (!PriorityPaletteIndex.TryGetValue(priority, out int paletteIdx))
                    {
                        // Default to first custom color if unknown priority
                        paletteIdx = 0;
                    }

                    // Retrieve the color from the workbook palette
                    Color priorityColor = workbook.Colors[paletteIdx];

                    // Apply the color to the corresponding point (bar)
                    ChartPoint point = durationSeries.Points[i];
                    point.Area.ForegroundColor = priorityColor;
                    // No explicit pattern property; the default solid fill is sufficient
                }

                // 6. Adjust axes to look like a Gantt chart
                chart.ValueAxis.MinValue = 0; // Start at day 0
                // Category axis reversal is not supported directly; omit this setting

                // 7. Calculate formulas and save the workbook
                workbook.CalculateFormula();
                string outputPath = "GanttChartWithPriorityColors.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the Gantt chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
