// Title: Apply the workbook's Accent5 theme color to a DataBar conditional formatting rule using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set data bar color from workbook Accent5 theme | Retrieve workbook theme Accent5 and use it in conditional formatting data bars | How to change Excel data bar color to a theme accent with Aspose.Cells | C# code example for Workbook.GetThemeColor with DataBar conditional formatting | Apply theme colors to data bars in an Aspose.Cells generated spreadsheet
// Tags: Workbook.GetThemeColor Accent5 usage | Aspose.Cells data bar conditional formatting | apply theme accent to data bar | C# set data bar color from workbook theme | Excel conditional formatting data bar styling with Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a new workbook, populates sample data, adds a DataBar conditional formatting rule to the Quantity column, retrieves the workbook's Accent5 theme color via Workbook.GetThemeColor, assigns that color to the DataBar, configures its display properties, and saves the result as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -----------------------------------------------------------------
            // 2. Populate some sample numeric data that will be visualized
            //    with data bars.
            // -----------------------------------------------------------------
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");

            string[] items = { "Apple", "Orange", "Banana", "Grapes", "Mango" };
            int[] qty = { 12, 5, 8, 15, 3 };

            for (int i = 0; i < items.Length; i++)
            {
                cells[i + 1, 0].PutValue(items[i]);   // Column A
                cells[i + 1, 1].PutValue(qty[i]);    // Column B
            }

            // -----------------------------------------------------------------
            // 3. Add a conditional formatting rule that uses a DataBar.
            // -----------------------------------------------------------------
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

            CellArea area = new CellArea
            {
                StartRow = 1,               // B2 (zero‑based)
                EndRow = items.Length,
                StartColumn = 1,
                EndColumn = 1
            };
            cfCollection.AddArea(area);

            int conditionIndex = cfCollection.AddCondition(FormatConditionType.DataBar);
            FormatCondition condition = cfCollection[conditionIndex];

            // -----------------------------------------------------------------
            // 4. Retrieve the theme's Accent5 color and apply it to the DataBar.
            // -----------------------------------------------------------------
            // Use Workbook.GetThemeColor to obtain the Accent5 color.
            Color accent5 = workbook.GetThemeColor(ThemeColorType.Accent5);

            DataBar dataBar = condition.DataBar;
            dataBar.Color = accent5;          // Apply Accent5 color.
            dataBar.ShowValue = true;         // Show the cell value next to the bar.
            dataBar.MinLength = 0;            // Start from 0% of the cell width.
            dataBar.MaxLength = 100;          // Fill up to 100% of the cell width.

            // -----------------------------------------------------------------
            // 5. Save the workbook to verify the result.
            // -----------------------------------------------------------------
            string outPath = "DataBar_Accent5.xlsx";
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
