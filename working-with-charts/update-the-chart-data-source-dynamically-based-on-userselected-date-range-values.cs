// Title: Dynamically update an Aspose.Cells chart’s data range based on a user‑provided date interval in C#
// Common Searches: C# Aspose.Cells change chart series range using start and end dates entered by the user | How to filter Excel chart data by date range with Aspose.Cells in a console application | Programmatically set chart category (X) axis to a date column in Aspose.Cells C# | Update column chart values range after selecting a date interval in Aspose.Cells | Aspose.Cells chart data source refresh after modifying worksheet rows based on dates
// Tags: update chart series range Aspose.Cells C# | set chart category data Aspose.Cells | filter worksheet rows by date Aspose.Cells | recalculate workbook formulas Aspose.Cells | dynamic chart data source Excel C#

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DynamicChartDataSource
{
    // The sample loads or creates an Excel workbook, asks the user for a start and end date, finds rows whose dates fall within that interval, clears the existing chart series, adds a new series referencing the filtered values range, assigns the matching date range as the category axis (using reflection when needed), recalculates any formulas, and saves the workbook with the updated chart data source.
    class Program
    {
        // Path to the workbook file. Adjust as needed.
        private const string WorkbookPath = "DataChart.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the workbook with sample data exists.
                Workbook workbook = EnsureSampleWorkbook();

                // Get the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Retrieve the chart that was created in EnsureSampleWorkbook.
                Chart chart = sheet.Charts[0];

                Console.WriteLine("Current chart data range:");
                Console.WriteLine($"  Values (Y)   : {chart.NSeries[0].Values}");

                // CategoryData may not be available in older versions; retrieve via reflection.
                try
                {
                    var catProp = chart.NSeries[0].GetType().GetProperty("CategoryData");
                    if (catProp != null)
                    {
                        var catValue = catProp.GetValue(chart.NSeries[0]) as string;
                        Console.WriteLine($"  Category (X) : {catValue}");
                    }
                }
                catch
                {
                    // Ignore if reflection fails.
                }

                // Prompt user for date range.
                Console.WriteLine("\nEnter start date (yyyy-MM-dd):");
                string startInput = Console.ReadLine();
                Console.WriteLine("Enter end date (yyyy-MM-dd):");
                string endInput = Console.ReadLine();

                if (!DateTime.TryParseExact(startInput, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                            DateTimeStyles.None, out DateTime startDate) ||
                    !DateTime.TryParseExact(endInput, "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                            DateTimeStyles.None, out DateTime endDate))
                {
                    Console.WriteLine("Invalid date format. Expected format is yyyy-MM-dd.");
                    return;
                }

                if (endDate < startDate)
                {
                    Console.WriteLine("End date must be greater than or equal to start date.");
                    return;
                }

                // Locate rows that fall within the selected date range.
                int firstDataRow = 2; // Data starts at row 2 (1‑based index) because row 1 holds headers.
                int lastRow = sheet.Cells.MaxDataRow; // Last row that contains data.

                int startRow = -1;
                int endRow = -1;

                for (int row = firstDataRow; row <= lastRow; row++)
                {
                    object cellValue = sheet.Cells[row - 1, 0].Value; // Column A (0‑based)
                    if (cellValue is DateTime dt)
                    {
                        if (dt >= startDate && startRow == -1)
                            startRow = row;
                        if (dt <= endDate)
                            endRow = row;
                    }
                }

                if (startRow == -1 || endRow == -1 || startRow > endRow)
                {
                    Console.WriteLine("No data found for the specified date range.");
                    return;
                }

                // Update the chart's data source.
                try
                {
                    // Clear existing series.
                    chart.NSeries.Clear();

                    // Values range (Column B)
                    string valuesRange = $"B{startRow}:B{endRow}";
                    // Category range (Column A)
                    string categoryRange = $"A{startRow}:A{endRow}";

                    // Add series with values only (overload that accepts values + isVertical flag).
                    chart.NSeries.Add(valuesRange, false);

                    // Set category data via reflection if the property exists.
                    var catProp = chart.NSeries[0].GetType().GetProperty("CategoryData");
                    if (catProp != null && catProp.CanWrite)
                    {
                        catProp.SetValue(chart.NSeries[0], categoryRange);
                    }

                    // Recalculate formulas if any.
                    workbook.CalculateFormula();

                    // Save the updated workbook.
                    string updatedPath = "DataChart_Updated.xlsx";
                    workbook.Save(updatedPath, SaveFormat.Xlsx);

                    Console.WriteLine("\nChart data source updated successfully.");
                    Console.WriteLine($"  New Category (X) : {categoryRange}");
                    Console.WriteLine($"  New Values (Y)   : {valuesRange}");
                    Console.WriteLine($"Updated workbook saved as '{updatedPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to update chart: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook EnsureSampleWorkbook()
        {
            try
            {
                if (File.Exists(WorkbookPath))
                {
                    // Load existing workbook.
                    return new Workbook(WorkbookPath);
                }

                // Create a new workbook.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Header row.
                cells["A1"].PutValue("Date");
                cells["B1"].PutValue("Sales");

                // Populate sample data: 30 days of sales.
                DateTime start = new DateTime(2023, 1, 1);
                Random rnd = new Random();

                for (int i = 0; i < 30; i++)
                {
                    DateTime currentDate = start.AddDays(i);
                    cells[i + 1, 0].PutValue(currentDate);
                    cells[i + 1, 1].PutValue(rnd.Next(50, 200));

                    // Apply date format to column A.
                    Style dateStyle = cells[i + 1, 0].GetStyle();
                    dateStyle.Number = 14; // Built‑in date format.
                    cells[i + 1, 0].SetStyle(dateStyle);
                }

                // Add a column chart that initially references the whole data set.
                int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 25, 7);
                Chart chart = ws.Charts[chartIndex];
                chart.NSeries.Add("B2:B31", false);
                // Set initial category data via reflection (handles older versions).
                var catProp = chart.NSeries[0].GetType().GetProperty("CategoryData");
                if (catProp != null && catProp.CanWrite)
                {
                    catProp.SetValue(chart.NSeries[0], "A2:A31");
                }
                chart.Title.Text = "Sales Over Time";

                // Save the workbook for future runs.
                wb.Save(WorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at '{WorkbookPath}'.");
                return wb;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create or load workbook: {ex.Message}");
                throw;
            }
        }
    }
}
