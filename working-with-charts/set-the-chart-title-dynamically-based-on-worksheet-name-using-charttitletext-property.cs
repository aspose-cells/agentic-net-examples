// Title: Dynamically assign worksheet name as chart title using Aspose.Cells Chart.Title.Text in C#
// Common Searches: Aspose.Cells C# set chart title to current worksheet name | How to use Chart.Title.Text for dynamic titles in multiple sheets | Create column charts with sheet-specific titles in Aspose.Cells | C# example of assigning worksheet name to chart title with Aspose.Cells
// Tags: Chart.Title.Text dynamic assignment | worksheet-specific chart titles Aspose.Cells | column chart creation with Aspose.Cells C# | set chart title from sheet name | save workbook with per-sheet chart titles

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTitleDynamic
{
    // The example creates a workbook with three worksheets, populates each with sample data, adds a column chart to each sheet, and sets the chart title to the worksheet's name using the Chart.Title.Text property. Titles are made visible and styled, then the workbook is saved as DynamicChartTitles.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Sample data for all worksheets
                string[,] sampleData = new string[,]
                {
                    { "Category", "Value" },
                    { "A", "10" },
                    { "B", "20" },
                    { "C", "30" }
                };

                // Create three worksheets, each with its own chart
                for (int i = 0; i < 3; i++)
                {
                    Worksheet sheet;

                    if (i == 0)
                    {
                        // Use the default first worksheet
                        sheet = workbook.Worksheets[0];
                    }
                    else
                    {
                        // Add a new worksheet and obtain its reference
                        int newIndex = workbook.Worksheets.Add();
                        sheet = workbook.Worksheets[newIndex];
                    }

                    // Assign a distinct name to the worksheet
                    sheet.Name = $"Sheet{i + 1}";

                    // Populate the worksheet with sample data
                    Cells cells = sheet.Cells;
                    for (int row = 0; row < sampleData.GetLength(0); row++)
                    {
                        for (int col = 0; col < sampleData.GetLength(1); col++)
                        {
                            cells[row, col].PutValue(sampleData[row, col]);
                        }
                    }

                    // Add a column chart to the worksheet
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data range for the chart (including headers)
                    chart.SetChartDataRange("A1:B4", true);

                    // Dynamically set the chart title to the worksheet name
                    chart.Title.Text = sheet.Name;
                    chart.Title.IsVisible = true;
                    chart.Title.Font.Size = 14;
                    chart.Title.Font.IsBold = true;
                }

                // Save the workbook
                string outputPath = "DynamicChartTitles.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
