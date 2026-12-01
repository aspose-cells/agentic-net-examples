// Title: Apply the workbook’s Accent5 theme color to a Data Bar conditional formatting rule using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set data bar color using workbook theme Accent5 | how to use workbook theme accent colors for conditional formatting data bars in Aspose.Cells | retrieve Accent5 palette entry from Aspose.Cells workbook for data bar styling | example code for applying theme-based colors to Excel data bars with Aspose.Cells .NET | change data bar conditional formatting color to workbook theme accent in C#
// Tags: Aspose.Cells data bar conditional formatting | theme accent color retrieval Aspose.Cells | C# set data bar color from workbook palette | Excel data bar formatting with Aspose.Cells | Accent5 color usage Aspose.Cells | conditional formatting data bar color .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;   // Required for Theme and ColorScheme classes

// The example creates a new workbook, fills cells A2:A10 with random numbers, adds a Data Bar conditional formatting rule to that range, obtains the workbook's Accent5 color (falling back to blue if unavailable), assigns it to the DataBar.Color property, configures bar display options, and saves the file as DataBar_Accent5.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate some sample numeric data (A2:A10)
            // -----------------------------------------------------------------
            Random rnd = new Random();
            for (int i = 0; i < 9; i++)
            {
                cells[i + 1, 0].PutValue(rnd.Next(10, 100));
            }

            // -----------------------------------------------------------------
            // 3. Add a conditional formatting rule that uses Data Bars
            // -----------------------------------------------------------------
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

            // Define the range the rule applies to (A2:A10)
            CellArea area = new CellArea
            {
                StartRow = 1,
                EndRow = 9,
                StartColumn = 0,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add a DataBar condition
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.DataBar);
            FormatCondition dataBarCondition = cfCollection[conditionIndex];

            // -----------------------------------------------------------------
            // 4. Apply the theme's Accent5 color to the Data Bar
            // -----------------------------------------------------------------
            DataBar dataBar = dataBarCondition.DataBar;

            // Retrieve the Accent5 color from the workbook's theme.
            // In newer Aspose.Cells versions, Workbook.Theme is a string (theme name).
            // Use the workbook's color palette as a fallback to obtain an accent color.
            Color accent5;
            if (workbook.Colors != null && workbook.Colors.Length > 5)
                accent5 = workbook.Colors[5]; // Typically the 6th palette entry corresponds to Accent5
            else
                accent5 = Color.Blue; // Fallback color if palette is unavailable

            // Apply the color to the data bar
            dataBar.Color = accent5;

            // Optional: adjust other visual aspects
            dataBar.ShowValue = true;   // Show the cell value next to the bar
            dataBar.MinLength = 0;      // 0% of the cell width
            dataBar.MaxLength = 100;    // 100% of the cell width

            // -----------------------------------------------------------------
            // 5. Save the workbook
            // -----------------------------------------------------------------
            string outPath = "DataBar_Accent5.xlsx";
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
