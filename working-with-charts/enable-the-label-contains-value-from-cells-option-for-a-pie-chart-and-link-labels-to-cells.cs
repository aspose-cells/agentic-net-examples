// Title: Display custom data labels from cells in a pie chart using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set pie chart data labels to values from a cell range | Enable ShowCellRange and LinkedSource for pie chart series labels in Aspose.Cells | Create a pie chart with custom label text from cells using Aspose.Cells in .NET | C# Aspose.Cells hide default values and use cell‑based labels for pie chart | Link pie chart slice labels to column C cells in an Excel workbook with Aspose.Cells
// Tags: pie chart label customization using Series.DataLabels in Aspose.Cells | ShowCellRange property for Excel chart labels C# | LinkedSource cell range linking for chart series Aspose.Cells | custom label formatting for pie slices Aspose.Cells | suppress default value labels in Aspose.Cells pie chart

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace EnableLabelContainsValueFromCells
{
    // The example creates a workbook, fills columns A‑C with categories, numeric values, and custom label text, adds a pie chart, and then enables the ShowCellRange option and sets the LinkedSource to the C2:C5 range so each slice displays the cell‑based label. It also hides the default numeric values, applies font styling, and saves the file as PieChart_LabelFromCells.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Populate sample data for the pie chart
                // ------------------------------------------------------------
                // Category names
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["A5"].PutValue("Dates");

                // Numeric values for the pie slices
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(25);
                sheet.Cells["B5"].PutValue(25);

                // Text that we want to appear as data labels (e.g., formatted strings)
                sheet.Cells["C1"].PutValue("Label Text");
                sheet.Cells["C2"].PutValue("30 pcs");
                sheet.Cells["C3"].PutValue("20 pcs");
                sheet.Cells["C4"].PutValue("25 pcs");
                sheet.Cells["C5"].PutValue("25 pcs");

                // ------------------------------------------------------------
                // Add a Pie chart to the worksheet
                // ------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 7, 0, 25, 10);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and categories (labels)
                pieChart.NSeries.Add("B2:B5", true);          // Values
                pieChart.NSeries.CategoryData = "A2:A5";     // Categories

                // ------------------------------------------------------------
                // Configure Data Labels to use values from cells
                // ------------------------------------------------------------
                // Access the first (and only) series in the pie chart
                Series series = pieChart.NSeries[0];

                // Enable the "Label Contains – Value From Cells" option
                series.DataLabels.ShowCellRange = true;       // Show the cell range as label content
                series.DataLabels.LinkedSource = "C2:C5";     // Link to the cells that contain the label text

                // Optional: hide the default value display to avoid duplication
                series.DataLabels.ShowValue = false;

                // Optional: format the label appearance
                series.DataLabels.Font.Color = Color.DarkBlue;
                series.DataLabels.Font.Size = 10;
                series.DataLabels.Font.IsBold = true;

                // ------------------------------------------------------------
                // Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PieChart_LabelFromCells.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pie chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
