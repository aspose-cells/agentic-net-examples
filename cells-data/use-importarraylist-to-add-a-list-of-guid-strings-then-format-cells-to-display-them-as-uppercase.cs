using System;
using System.Collections;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Prepare an ArrayList of GUID strings
        ArrayList guidList = new ArrayList();
        for (int i = 0; i < 10; i++)
        {
            guidList.Add(Guid.NewGuid().ToString());
        }

        // Import the ArrayList into the worksheet starting at cell A1
        cells.ImportArrayList(guidList, 0, 0, false);

        // Convert imported GUID strings to uppercase for display
        for (int row = 0; row < guidList.Count; row++)
        {
            Cell cell = cells[row, 0];
            if (cell.Value != null)
            {
                cell.PutValue(cell.StringValue.ToUpper());
            }
        }

        // Save the workbook
        workbook.Save("GuidList.xlsx", SaveFormat.Xlsx);
    }
}