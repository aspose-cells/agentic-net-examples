using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load the existing workbook (preserves all original data)
        Workbook workbook = new Workbook("input.xlsx");

        // Access the first worksheet (you can modify any worksheet as needed)
        Worksheet sheet = workbook.Worksheets[0];

        // Example geometry changes:
        // Set the width of column A to 20 characters
        sheet.Cells.SetColumnWidth(0, 20);

        // Set the height of row 1 to 30 points
        sheet.Cells.SetRowHeight(0, 30);

        // You can add more geometry modifications here (e.g., merge cells, adjust page setup, etc.)

        // Save the workbook to a new XLSX file while keeping original data intact
        workbook.Save("output.xlsx", SaveFormat.Xlsx);
    }
}