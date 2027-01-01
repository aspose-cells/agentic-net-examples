// Title: How to apply a built‑in alternating‑row table style to a large Excel worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply TableStyleMedium2 to Excel table with 1000 rows | C# add ListObject with alternating row colors using Aspose.Cells | Set built‑in table style for large dataset in Aspose.Cells .NET | Create Excel table with banded rows programmatically in Aspose.Cells | Apply medium table style to worksheet range Aspose.Cells C#
// Tags: Aspose.Cells TableStyleMedium2 usage | C# ListObject alternating row colors | apply built‑in table style Excel .NET | format large worksheet table Aspose.Cells | Excel table banded rows Aspose.Cells C#

using Aspose.Cells;
using Aspose.Cells.Tables;
using System;
using System.IO;

// The example creates a workbook, fills 1,000 rows of data, defines a range, adds a ListObject named "Table1", sets its TableStyleType to TableStyleMedium2 to enable alternating row colors, and saves the file as TableWithAlternatingRows.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate the worksheet with sample data (large data set)
            for (int i = 0; i < 1000; i++)
            {
                sheet.Cells[i, 0].PutValue($"Item {i + 1}");
                sheet.Cells[i, 1].PutValue(i * 10);
            }

            // Define the range that will become the table (including header row)
            int firstRow = 0;
            int firstColumn = 0;
            int totalRows = 1000;      // number of data rows + header
            int totalColumns = 2;      // number of columns

            // Build the address string for the table range (e.g., "A1:B1000")
            string startCell = CellsHelper.CellIndexToName(firstRow, firstColumn);
            string endCell = CellsHelper.CellIndexToName(firstRow + totalRows - 1, firstColumn + totalColumns - 1);
            string tableRange = $"{startCell}:{endCell}";

            // Add a ListObject (Excel table) to the worksheet; provide a name for the table
            int tableIndex = sheet.ListObjects.Add("Table1", tableRange, true);
            ListObject table = sheet.ListObjects[tableIndex];

            // Apply a built‑in table style that includes alternating row colors
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // Determine output path and ensure directory exists
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "TableWithAlternatingRows.xlsx");
            string outputDir = Path.GetDirectoryName(outputPath) ?? string.Empty;
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
