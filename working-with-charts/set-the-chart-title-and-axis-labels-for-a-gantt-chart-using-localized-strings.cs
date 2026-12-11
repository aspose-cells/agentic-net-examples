// Title: Set French chart title and axis labels on a Gantt‑style stacked bar chart with Aspose.Cells for .NET
// Common Searches: how to change chart title language in Aspose.Cells C# | Aspose.Cells set custom axis title for stacked bar chart | localize Gantt chart labels using SettableChartGlobalizationSettings in .NET | C# example for applying French titles to an Aspose.Cells chart | retrieve default chart globalization strings with Aspose.Cells
// Tags: set chart title with SettableChartGlobalizationSettings | customize axis labels for stacked bar chart | localize Gantt chart text using Aspose.Cells | Aspose.Cells chart globalization settings C# | export Gantt chart to XLSX with Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace GanttChartLocalized
{
    // The example creates a workbook, fills it with task data, adds a stacked‑bar chart that mimics a Gantt chart, obtains default globalization strings, defines French titles via SettableChartGlobalizationSettings, assigns the custom chart title, category‑axis title, and value‑axis title, then saves the file as GanttChartLocalized.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate data for a simple Gantt chart
                // -------------------------------------------------
                // Columns: A - Task Name, B - Start Date, C - Duration (days)
                sheet.Cells["A1"].PutValue("Task");
                sheet.Cells["B1"].PutValue("Start");
                sheet.Cells["C1"].PutValue("Duration");

                sheet.Cells["A2"].PutValue("Planning");
                sheet.Cells["A3"].PutValue("Design");
                sheet.Cells["A4"].PutValue("Development");
                sheet.Cells["A5"].PutValue("Testing");

                sheet.Cells["B2"].PutValue(new DateTime(2021, 12, 1));
                sheet.Cells["B3"].PutValue(new DateTime(2021, 12, 5));
                sheet.Cells["B4"].PutValue(new DateTime(2021, 12, 10));
                sheet.Cells["B5"].PutValue(new DateTime(2021, 12, 20));

                sheet.Cells["C2"].PutValue(4); // 4 days
                sheet.Cells["C3"].PutValue(5); // 5 days
                sheet.Cells["C4"].PutValue(8); // 8 days
                sheet.Cells["C5"].PutValue(3); // 3 days

                // -------------------------------------------------
                // 2. Add a Gantt‑like chart (Stacked Bar)
                // -------------------------------------------------
                // Use BarStacked as the stacked bar chart type (compatible with all versions)
                int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 7, 0, 25, 10);
                Chart ganttChart = sheet.Charts[chartIndex];

                // First series – Start dates (base, will be hidden)
                ganttChart.NSeries.Add("B2:B5", true);
                // Second series – Durations (visible bars)
                ganttChart.NSeries.Add("C2:C5", false);

                // Set category (task) labels for both series
                ganttChart.NSeries.CategoryData = "A2:A5";

                // Hide the start‑date series by making it transparent
                ganttChart.NSeries[0].IsColorVaried = false;
                ganttChart.NSeries[0].Area.ForegroundColor = Color.Transparent;

                // -------------------------------------------------
                // 3. Obtain default (culture‑aware) strings
                // -------------------------------------------------
                ChartGlobalizationSettings defaultSettings = new ChartGlobalizationSettings();
                string defaultChartTitle = defaultSettings.GetChartTitleName(); // e.g., "Chart Title"
                string defaultAxisTitle = defaultSettings.GetAxisTitleName(); // generic axis title

                // -------------------------------------------------
                // 4. Provide custom localized strings (French example)
                // -------------------------------------------------
                SettableChartGlobalizationSettings customSettings = new SettableChartGlobalizationSettings();
                customSettings.SetChartTitleName("Plan de projet"); // Chart title in French
                customSettings.SetAxisTitleName("Tâches");         // Category axis title in French
                string valueAxisTitle = "Durée (jours)";           // Value axis title

                // -------------------------------------------------
                // 5. Apply titles to the chart
                // -------------------------------------------------
                ganttChart.Title.Text = customSettings.GetChartTitleName();               // Chart title
                ganttChart.CategoryAxis.Title.Text = customSettings.GetAxisTitleName();   // Category axis
                ganttChart.ValueAxis.Title.Text = valueAxisTitle;                         // Value axis

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                string outputPath = "GanttChartLocalized.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
