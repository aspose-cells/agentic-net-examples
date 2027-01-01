// Title: How to programmatically toggle visibility of individual Waterfall chart series using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide specific series in a Waterfall chart at runtime | set series IsFiltered property based on user input using Aspose.Cells .NET | programmatically show or hide waterfall chart series in Excel with Aspose.Cells | toggle visibility of chart series in an Aspose.Cells console application | C# console app to control Waterfall chart series visibility in generated XLSX
// Tags: waterfall chart series IsFiltered Aspose.Cells | programmatic series hide show Excel .NET | Aspose.Cells NSeries visibility management | C# control chart series visibility | Excel waterfall chart series toggle Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace WaterfallSeriesVisibilityToggle
{
    // The example creates a workbook, adds a Waterfall chart with multiple series, displays each series' hidden state, reads console commands to hide or show a selected series by setting Series.IsFiltered, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 2. Populate sample data for a Waterfall chart.
                //    Column A – Categories, Column B – Values.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "Start", "Revenue", "Cost", "Profit", "Tax", "End" };
                double[] values = { 0, 120, -40, 80, -20, 0 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]); // A column
                    sheet.Cells[i + 2, 1].PutValue(values[i]);    // B column
                }

                // -----------------------------------------------------------------
                // 3. Add a Waterfall chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Waterfall Example";

                // Add a single series that uses the values in column B.
                // The categories are taken from column A.
                chart.NSeries.Add("B2:B7", true);
                chart.NSeries.CategoryData = "A2:A7";

                // For demonstration, we will add two additional dummy series.
                // These series will be toggled on/off to illustrate visibility control.
                // They are not part of the waterfall visual but serve as placeholders.
                chart.NSeries.Add("B2:B7", true); // Series 1 (duplicate)
                chart.NSeries.Add("B2:B7", true); // Series 2 (duplicate)

                // Set distinct names so the user can identify them.
                chart.NSeries[0].Name = "Main Waterfall";
                chart.NSeries[1].Name = "Aux Series 1";
                chart.NSeries[2].Name = "Aux Series 2";

                // -----------------------------------------------------------------
                // 4. Display current series visibility status.
                // -----------------------------------------------------------------
                Console.WriteLine("Current series visibility (IsFiltered = true means hidden):");
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    Series s = chart.NSeries[i];
                    Console.WriteLine($"  [{i}] {s.Name} – Hidden: {s.IsFiltered}");
                }

                // -----------------------------------------------------------------
                // 5. Ask the user which series to toggle.
                //    Input format: seriesIndex hide|show (e.g., "1 hide")
                //    Enter an empty line to finish.
                // -----------------------------------------------------------------
                Console.WriteLine("\nEnter commands to toggle series visibility.");
                Console.WriteLine("Format: <seriesIndex> <hide|show>");
                Console.WriteLine("Example: 2 hide   (will hide series with index 2)");
                Console.WriteLine("Press ENTER on an empty line to finish.\n");

                while (true)
                {
                    Console.Write("> ");
                    string line = Console.ReadLine();
                    if (string.IsNullOrWhiteSpace(line))
                        break;

                    string[] parts = line.Trim().Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length != 2 ||
                        !int.TryParse(parts[0], out int idx) ||
                        idx < 0 || idx >= chart.NSeries.Count ||
                        !(parts[1].Equals("hide", StringComparison.OrdinalIgnoreCase) ||
                          parts[1].Equals("show", StringComparison.OrdinalIgnoreCase)))
                    {
                        Console.WriteLine("Invalid command. Please use the correct format.");
                        continue;
                    }

                    bool hide = parts[1].Equals("hide", StringComparison.OrdinalIgnoreCase);
                    Series targetSeries = chart.NSeries[idx];
                    targetSeries.IsFiltered = hide; // true = hidden, false = visible

                    Console.WriteLine($"Series [{idx}] \"{targetSeries.Name}\" is now {(hide ? "hidden" : "visible")}.");
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outFile = "WaterfallSeriesVisibility.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outFile}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
