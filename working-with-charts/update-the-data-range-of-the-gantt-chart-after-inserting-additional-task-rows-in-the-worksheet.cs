// Title: How to extend a Gantt chart’s data range after inserting task rows using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add rows and automatically extend Gantt chart series range | update chart NSeries values after inserting new rows in an Excel workbook with Aspose.Cells | C# calculate absolute address range for a chart after row insertion | extend Gantt chart data source to include newly added tasks using Aspose.Cells | refresh Excel Gantt chart programmatically after inserting task rows
// Tags: chart series range extension Aspose.Cells | row insertion with chart data refresh C# | Gantt chart dynamic data range Excel | absolute cell address generation Aspose.Cells | NSeries value assignment after row insert

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace GanttChartUpdater
{
    // The example loads or creates a workbook containing a Gantt chart, inserts additional task rows, fills them with sample data, computes absolute cell ranges for task names, start dates, and durations, updates the chart's NSeries values and category data to cover the new rows, and saves the workbook with the refreshed chart.
    class Program
    {
        private static string GetColumnName(int columnIndex)
        {
            const int LettersInAlphabet = 26;
            string columnName = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % LettersInAlphabet;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / LettersInAlphabet;
            }

            return columnName;
        }

        private static string GetAbsoluteAddress(int rowIndex, int columnIndex)
        {
            // Excel rows are 1‑based in the address string.
            return $"${GetColumnName(columnIndex)}${rowIndex + 1}";
        }

        /// <summary>
        /// Builds an absolute range address (e.g., "$B$2:$C$10").
        /// </summary>
        private static string GetAbsoluteRange(int startRow, int startColumn, int endRow, int endColumn)
        {
            return $"{GetAbsoluteAddress(startRow, startColumn)}:{GetAbsoluteAddress(endRow, endColumn)}";
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook that already contains a Gantt chart.
                //    If the file does not exist, we create a minimal example.
                // -----------------------------------------------------------------
                string inputPath = "GanttChart.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleGanttWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Access the first worksheet (assumed to contain the Gantt chart).
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 3. Insert additional task rows.
                //    For demonstration we insert 2 rows after the current last task row.
                // -----------------------------------------------------------------
                int insertAfterRow = cells.MaxDataRow; // zero‑based index of the last row with data
                int rowsToInsert = 2;

                // Insert rows – the new rows will be empty and shift existing rows down.
                cells.InsertRows(insertAfterRow + 1, rowsToInsert);
                Console.WriteLine($"Inserted {rowsToInsert} rows after row {insertAfterRow + 1}.");

                // -----------------------------------------------------------------
                // 4. Populate the newly inserted rows with sample task data.
                //    Columns:
                //      A – Task name (category axis)
                //      B – Start date (as Excel serial number)
                //      C – Duration (in days)
                // -----------------------------------------------------------------
                int firstNewRow = insertAfterRow + 1; // zero‑based index of the first new row
                for (int i = 0; i < rowsToInsert; i++)
                {
                    int row = firstNewRow + i;
                    cells[$"A{row + 1}"].PutValue($"New Task {i + 1}");
                    cells[$"B{row + 1}"].PutValue(DateTime.Today.AddDays(i));
                    cells[$"C{row + 1}"].PutValue(5 + i);
                }
                Console.WriteLine("Populated inserted rows with sample task data.");

                // -----------------------------------------------------------------
                // 5. Locate the chart in the worksheet.
                //    We simply take the first chart (any type) for this demo.
                // -----------------------------------------------------------------
                Chart chart = sheet.Charts.Count > 0 ? sheet.Charts[0] : null;

                if (chart == null)
                {
                    Console.WriteLine("No chart found in the worksheet. Exiting.");
                    return;
                }

                // -----------------------------------------------------------------
                // 6. Update the chart data ranges to include the newly added rows.
                // -----------------------------------------------------------------
                int dataStartRow = 1; // assuming header is in row 0 (zero‑based)
                int dataEndRow = cells.MaxDataRow; // zero‑based index of the last row with data
                int taskNameCol = 0; // column A
                int startDateCol = 1; // column B
                int durationCol = 2; // column C

                string startDateRange = GetAbsoluteRange(dataStartRow, startDateCol, dataEndRow, startDateCol);
                string durationRange = GetAbsoluteRange(dataStartRow, durationCol, dataEndRow, durationCol);
                string taskNameRange = GetAbsoluteRange(dataStartRow, taskNameCol, dataEndRow, taskNameCol);

                if (chart.NSeries.Count >= 2)
                {
                    chart.NSeries[0].Values = $"={sheet.Name}!{startDateRange}";
                    chart.NSeries[1].Values = $"={sheet.Name}!{durationRange}";
                    chart.NSeries.CategoryData = $"={sheet.Name}!{taskNameRange}";
                    Console.WriteLine("Chart data ranges have been updated:");
                    Console.WriteLine($"  Start dates range: {chart.NSeries[0].Values}");
                    Console.WriteLine($"  Durations range:   {chart.NSeries[1].Values}");
                    Console.WriteLine($"  Category (tasks) : {chart.NSeries.CategoryData}");
                }
                else
                {
                    Console.WriteLine($"Unexpected number of series in the chart: {chart.NSeries.Count}. Expected at least 2.");
                }

                // -----------------------------------------------------------------
                // 7. Save the updated workbook.
                // -----------------------------------------------------------------
                string outputPath = "GanttChartUpdated.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated chart to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a minimal workbook containing a sample chart for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleGanttWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Task");
            cells["B1"].PutValue("Start");
            cells["C1"].PutValue("Duration");

            // Sample tasks
            string[] tasks = { "Planning", "Design", "Implementation", "Testing", "Deployment" };
            DateTime startDate = DateTime.Today;
            int[] durations = { 5, 8, 15, 7, 3 };

            for (int i = 0; i < tasks.Length; i++)
            {
                int row = i + 2; // Excel rows start at 1; row 2 is first data row
                cells[$"A{row}"].PutValue(tasks[i]);
                cells[$"B{row}"].PutValue(startDate.AddDays(i * 2));
                cells[$"C{row}"].PutValue(durations[i]);
            }

            // Add a simple bar chart (used as a placeholder for a Gantt chart)
            int chartIndex = ws.Charts.Add(ChartType.Bar, 7, 0, 25, 8);
            Chart chart = ws.Charts[chartIndex];

            int lastDataRow = cells.MaxDataRow; // zero‑based
            string startRange = GetAbsoluteRange(1, 1, lastDataRow, 1); // B2:B...
            string durationRange = GetAbsoluteRange(1, 2, lastDataRow, 2); // C2:C...
            string taskRange = GetAbsoluteRange(1, 0, lastDataRow, 0); // A2:A...

            // First series – Start dates
            chart.NSeries.Add($"={ws.Name}!{startRange}", true);
            // Second series – Durations
            chart.NSeries.Add($"={ws.Name}!{durationRange}", true);
            // Category (task names)
            chart.NSeries.CategoryData = $"={ws.Name}!{taskRange}";

            chart.Title.Text = "Project Schedule (Sample)";
            chart.Legend.Position = LegendPositionType.Bottom;

            return wb;
        }
    }
}
