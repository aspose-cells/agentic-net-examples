using Aspose.Cells;
using System;
using System.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Two‑dimensional array of strings (including header row)
            string[,] data = new string[,]
            {
                { "Name", "Age", "Country" },
                { "Alice", "30", "USA" },
                { "Bob", "25", "UK" },
                { "Charlie", "28", "Canada" }
            };

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Import the array starting at cell A1 (row 0, column 0)
            cells.ImportTwoDimensionArray(data, 0, 0);

            // Create a custom style for the header row
            Style headerStyle = workbook.CreateStyle();
            Font headerFont = headerStyle.Font;
            headerFont.IsBold = true;          // Bold text
            headerFont.Size = 12;              // Font size 12
            headerFont.Color = Color.Blue;    // Blue font color

            // Optional: set a background color for the header cells
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;

            // Apply the style to the header row (first row)
            int columnCount = data.GetLength(1);
            Aspose.Cells.Range headerRange = sheet.Cells.CreateRange(0, 0, 1, columnCount);
            StyleFlag styleFlag = new StyleFlag
            {
                Font = true,
                CellShading = true
            };
            headerRange.ApplyStyle(headerStyle, styleFlag);

            // Save the workbook to a file
            workbook.Save("Output.xlsx", SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}