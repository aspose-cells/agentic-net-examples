using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Sample boolean array – in a real scenario this could come from any source
        bool[] boolValues = new bool[] { true, false, true, true, false, false, true };

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Define two styles: one for true (green) and one for false (red)
        Style trueStyle = workbook.CreateStyle();
        trueStyle.ForegroundColor = Color.Green;
        trueStyle.Pattern = BackgroundType.Solid;

        Style falseStyle = workbook.CreateStyle();
        falseStyle.ForegroundColor = Color.Red;
        falseStyle.Pattern = BackgroundType.Solid;

        // Apply the styles while writing the boolean values to the sheet
        // We'll write them vertically starting at cell A1
        for (int i = 0; i < boolValues.Length; i++)
        {
            // Write the boolean value as text for clarity
            Cell cell = cells[i, 0]; // Row i, Column 0 (A column)
            cell.PutValue(boolValues[i] ? "TRUE" : "FALSE");

            // Assign the appropriate style based on the boolean value
            cell.SetStyle(boolValues[i] ? trueStyle : falseStyle);
        }

        // Save the workbook to a file
        string outputPath = "BooleanArrayStyled.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}