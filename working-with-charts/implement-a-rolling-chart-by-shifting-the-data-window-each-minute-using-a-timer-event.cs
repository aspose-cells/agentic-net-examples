// Title: Create a minute‑interval rolling line chart in C# using Aspose.Cells and System.Timers
// Common Searches: C# Aspose.Cells example for updating an Excel line chart every minute with a timer | how to shift chart data range dynamically in Aspose.Cells .NET | rolling data window chart using System.Timers and Aspose.Cells | auto‑refresh Excel chart series in a .NET console application | timer‑driven sliding window chart with Aspose.Cells workbook
// Tags: Aspose.Cells timer‑driven chart update | C# sliding window line chart Excel | dynamic chart data range Aspose.Cells | periodic chart refresh System.Timers | rolling data window Excel workbook .NET

using System;
using System.IO;
using System.Timers;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RollingChartDemo
{
    // The sample creates a new workbook, fills column A with minute‑spaced timestamps and column B with random values, adds a line chart, and uses a System.Timers.Timer set to 60 seconds to shift a ten‑row sliding window. On each tick the chart’s series and category ranges are updated, the chart is recalculated, and the workbook is saved with a timestamped filename, wrapping to the start when the end of the data is reached.
    class Program
    {
        // Configuration constants
        private const int WindowSize = 10;          // Number of data points shown in the chart at any time
        private const int TimerIntervalMs = 60000;  // 1 minute

        // Workbook and chart objects shared across timer callbacks
        private static Workbook _workbook;
        private static Worksheet _worksheet;
        private static Chart _chart;

        // Data tracking
        private static int _totalDataRows;   // Total rows of data (excluding header)
        private static int _currentStartRow; // Zero‑based index of the first row in the current window

        // Timer for rolling updates (fully qualified to avoid ambiguity)
        private static System.Timers.Timer _timer;

        static void Main(string[] args)
        {
            try
            {
                InitializeWorkbookAndChart();
                InitializeTimer();

                Console.WriteLine("Rolling chart started. Press ENTER to stop...");
                Console.ReadLine(); // Keep the application alive until user decides to stop
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up timer resources
                _timer?.Stop();
                _timer?.Dispose();
            }
        }

        private static void InitializeWorkbookAndChart()
        {
            try
            {
                // Create a new workbook and get the first worksheet
                _workbook = new Workbook();
                _worksheet = _workbook.Worksheets[0];
                Cells cells = _worksheet.Cells;

                // Create a style for date‑time values
                Style dateStyle = _workbook.CreateStyle();
                dateStyle.Custom = "m/d/yyyy h:mm";

                // Populate header
                cells["A1"].PutValue("Timestamp");
                cells["B1"].PutValue("Value");

                // Generate sample data: 100 rows of timestamps (minutes) and random values
                Random rnd = new Random();
                DateTime startTime = DateTime.Now.AddHours(-2); // start 2 hours ago
                for (int i = 0; i < 100; i++)
                {
                    // Column A: timestamp
                    Cell timestampCell = cells[i + 1, 0];
                    timestampCell.PutValue(startTime.AddMinutes(i));
                    timestampCell.SetStyle(dateStyle);

                    // Column B: random value between 0 and 100
                    cells[i + 1, 1].PutValue(rnd.NextDouble() * 100);
                }

                _totalDataRows = 100; // we added 100 data rows
                _currentStartRow = 0; // start at the first data row

                // Add a line chart positioned below the data
                int chartIndex = _worksheet.Charts.Add(ChartType.Line, 12, 0, 30, 8);
                _chart = _worksheet.Charts[chartIndex];

                // Add the first series (initial window)
                string initialValuesRange = GetValuesRange(_currentStartRow);
                string initialCategoryRange = GetCategoryRange(_currentStartRow);
                _chart.NSeries.Add(initialValuesRange, true);
                _chart.NSeries.CategoryData = initialCategoryRange;
                _chart.Title.Text = "Rolling Data Window (updates every minute)";

                // Save the initial workbook for reference
                string initialFile = "RollingChart_Initial.xlsx";
                _workbook.Save(initialFile);
                Console.WriteLine($"Initial workbook saved as {initialFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error initializing workbook and chart: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                throw; // Re‑throw to be caught by Main
            }
        }

        private static void InitializeTimer()
        {
            _timer = new System.Timers.Timer(TimerIntervalMs);
            _timer.Elapsed += OnTimerElapsed;
            _timer.AutoReset = true;
            _timer.Enabled = true;
            Console.WriteLine($"Timer started with interval {TimerIntervalMs / 1000} seconds.");
        }

        private static void OnTimerElapsed(object sender, ElapsedEventArgs e)
        {
            try
            {
                // Advance the window start row
                _currentStartRow++;

                // If we have reached the end, wrap around to the beginning
                if (_currentStartRow + WindowSize > _totalDataRows)
                {
                    _currentStartRow = 0;
                }

                // Build new range strings
                string newValuesRange = GetValuesRange(_currentStartRow);
                string newCategoryRange = GetCategoryRange(_currentStartRow);

                // Update the series data source
                _chart.NSeries[0].Values = newValuesRange;
                _chart.NSeries.CategoryData = newCategoryRange;

                // Force chart recalculation
                _chart.Calculate();

                // Save a snapshot of the workbook after each update (optional but useful for verification)
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string fileName = $"RollingChart_{timestamp}.xlsx";
                _workbook.Save(fileName);
                Console.WriteLine($"{DateTime.Now}: Chart window shifted. Workbook saved as {fileName}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during timer update: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string GetValuesRange(int startRowZeroBased)
        {
            int startRowOneBased = startRowZeroBased + 2; // +1 for header row, +1 because Excel rows start at 1
            int endRowOneBased = startRowOneBased + WindowSize - 1;
            return $"B{startRowOneBased}:B{endRowOneBased}";
        }

        /// <summary>
        /// Returns the Excel address string for the Category (X‑axis) range of the current window.
        /// Example: "A2:A11"
        /// </summary>
        private static string GetCategoryRange(int startRowZeroBased)
        {
            int startRowOneBased = startRowZeroBased + 2;
            int endRowOneBased = startRowOneBased + WindowSize - 1;
            return $"A{startRowOneBased}:A{endRowOneBased}";
        }
    }
}
