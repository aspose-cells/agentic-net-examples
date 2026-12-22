using Aspose.Cells;
using System;
using System.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Define the boolean array to import
            bool[,] boolData = new bool[,]
            {
                { true, false, true },
                { false, true, false }
            };

            int rows = boolData.GetLength(0);
            int cols = boolData.GetLength(1);

            // Populate cells with boolean values and apply background colors
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    Cell cell = sheet.Cells[i, j];
                    cell.PutValue(boolData[i, j]); // set the boolean value

                    Style style = cell.GetStyle();

                    // Set green for true, red for false
                    if (boolData[i, j])
                        style.ForegroundColor = Color.Green;
                    else
                        style.ForegroundColor = Color.Red;

                    style.Pattern = BackgroundType.Solid;
                    cell.SetStyle(style);
                }
            }

            // Save the workbook to a file
            workbook.Save("BooleanColors.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}