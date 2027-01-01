using System;
using System.Collections;
using Aspose.Cells;

public class EnumExportExample
{
    // Sample enum
    enum MyEnum
    {
        First = 0,
        Second = 1,
        Third = 2
    }

    public static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Prepare an ArrayList with enum values
            ArrayList enumList = new ArrayList
            {
                MyEnum.First,
                MyEnum.Second,
                MyEnum.Third,
                MyEnum.First,
                MyEnum.Second
            };

            // Import the ArrayList into the worksheet starting at cell A1 (row 0, column 0)
            // Parameters: list, startRow, startColumn, isVertical (false = horizontal)
            cells.ImportArrayList(enumList, 0, 0, false);

            // Build a custom number format that maps enum numeric values to their names
            // Format: [=0]"First";[=1]"Second";[=2]"Third";General
            string customFormat = "[=0]\"First\";[=1]\"Second\";[=2]\"Third\";General";

            // Create a style with the custom number format
            Style style = workbook.CreateStyle();
            style.Custom = customFormat;

            // Define which style attributes to apply (only the number format)
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;

            // Apply the style to the range that contains the imported values
            int rowCount = enumList.Count;
            Aspose.Cells.Range range = cells.CreateRange(0, 0, rowCount, 1);
            range.ApplyStyle(style, flag);

            // Save the workbook
            workbook.Save("EnumDisplay.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}