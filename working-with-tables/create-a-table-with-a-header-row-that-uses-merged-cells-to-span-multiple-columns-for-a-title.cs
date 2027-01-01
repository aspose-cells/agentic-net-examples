using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // For TableStyleType

class Program
{
    static void Main()
    {
        // Path to the output Excel file
        const string outputPath = "MergedHeaderTable.xlsx";

        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Report";

            // -------------------------------------------------
            // 1. Create a merged title that spans columns A to D
            // -------------------------------------------------
            Cell titleCell = sheet.Cells["A1"];
            titleCell.PutValue("Quarterly Sales Report");

            // Merge cells A1:D1 (row 0, column 0, 1 row, 4 columns)
            sheet.Cells.Merge(0, 0, 1, 4);

            // Apply formatting to the merged title
            Style titleStyle = workbook.CreateStyle();
            titleStyle.Font.IsBold = true;
            titleStyle.Font.Size = 16;
            titleStyle.HorizontalAlignment = TextAlignmentType.Center;
            titleStyle.VerticalAlignment = TextAlignmentType.Center;
            titleCell.SetStyle(titleStyle);

            // Adjust the row height for better appearance
            sheet.Cells.SetRowHeight(0, 25);

            // -------------------------------------------------
            // 2. Populate sample data for the table (starting at row 3)
            // -------------------------------------------------
            sheet.Cells["A3"].PutValue("Product");
            sheet.Cells["B3"].PutValue("Region");
            sheet.Cells["C3"].PutValue("Units Sold");
            sheet.Cells["D3"].PutValue("Revenue");

            string[,] data = new string[,]
            {
                { "Widget", "North", "120", "4800" },
                { "Widget", "South", "150", "6000" },
                { "Gadget", "North", "200", "10000" },
                { "Gadget", "South", "180", "9000" }
            };

            int startRow = 4; // Zero‑based index where data begins
            for (int i = 0; i < data.GetLength(0); i++)
            {
                for (int j = 0; j < data.GetLength(1); j++)
                {
                    sheet.Cells[startRow + i, j].PutValue(data[i, j]);
                }
            }

            // -------------------------------------------------
            // 3. Convert the range into an Excel table (ListObject)
            // -------------------------------------------------
            int totalRows = data.GetLength(0) + 1; // +1 for header row
            int totalColumns = data.GetLength(1);

            // Add the ListObject (table) to the worksheet.
            int tableIndex = sheet.ListObjects.Add(0, startRow - 1, totalRows, totalColumns, true);
            ListObject table = sheet.ListObjects[tableIndex];

            // Set a built‑in table style
            table.TableStyleType = TableStyleType.TableStyleMedium9;

            // Optionally, give the table a name (if supported by the library version)
            // Commented out because some versions of Aspose.Cells do not expose the Name property.
            // table.Name = "SalesData";

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            // Ensure the output directory exists
            string directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing
            Console.Error.WriteLine("An error occurred while creating the workbook:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}