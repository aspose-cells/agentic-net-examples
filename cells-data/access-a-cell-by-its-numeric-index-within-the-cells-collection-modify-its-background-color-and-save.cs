using Aspose.Cells;
using System.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Get the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Access a cell by numeric row and column index (zero‑based)
        int rowIndex = 1;      // second row
        int columnIndex = 2;   // third column
        Cell cell = sheet.Cells[rowIndex, columnIndex];

        // Optional: put a value to see the change
        cell.PutValue("Sample");

        // Create a style with a solid background color
        Style style = workbook.CreateStyle();
        style.ForegroundColor = Color.Yellow;
        style.Pattern = BackgroundType.Solid;

        // Apply the style to the cell (only background)
        StyleFlag flag = new StyleFlag();
        flag.CellShading = true;
        cell.SetStyle(style, flag);

        // Save the workbook to a file
        workbook.Save("output.xlsx");
    }
}