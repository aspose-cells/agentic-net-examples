// Title: How to apply a Data Bar conditional format with the workbook's Accent4 theme color using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set data bar color to workbook theme Accent4 | Create data bar conditional formatting using theme colors in Aspose.Cells .NET | Apply data bar to range B1:B10 and show values with Accent4 color in C# | Use GetThemeColor to color DataBar in Aspose.Cells conditional formatting | Configure data bar min and max length percentages in an Aspose.Cells workbook
// Tags: Aspose.Cells DataBar API usage | GetThemeColor Accent4 for conditional formatting | C# apply data bar to numeric range B1:B10 | Excel theme colors in Aspose.Cells | DataBar ShowValue and length settings

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, fills cells B1:B10 with numeric values from -50 to 150, adds a DataBar conditional formatting rule to that range, sets the bar color to the workbook's Accent4 theme color via GetThemeColor, enables value display, defines the bar length from 0% to 100%, and saves the file as DataBarAccent4.xlsx while handling any exceptions.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample numeric data in column B (index 1)
            for (int row = 0; row < 10; row++)
            {
                // Values ranging from -50 to 150
                double value = (row - 2) * 25; // -50, -25, 0, 25, ..., 150
                cells[row, 1].PutValue(value);
            }

            // Add a conditional formatting collection to the worksheet
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Define the range for the data bar (B1:B10)
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 1,
                EndColumn = 1
            };
            cfCollection.AddArea(area);

            // Add a DataBar condition
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.DataBar);
            FormatCondition condition = cfCollection[conditionIndex];

            // Configure the DataBar
            DataBar dataBar = condition.DataBar;

            // Use the workbook's theme Accent4 color for the bar
            dataBar.Color = workbook.GetThemeColor(ThemeColorType.Accent4);

            // Show the cell values alongside the bar
            dataBar.ShowValue = true;

            // Set length percentages (0% to 100% of the cell width)
            dataBar.MinLength = 0;   // 0%
            dataBar.MaxLength = 100; // 100%

            // Save the workbook
            string outputPath = "DataBarAccent4.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output full exception details for debugging
            Console.WriteLine("An error occurred while applying the data bar conditional format:");
            Console.WriteLine(ex.ToString());
        }
    }
}
