using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Define header titles
            string[] headers = { "ID", "Name", "Quantity", "Price", "Total" };

            // Populate header row (row 0) and apply header style
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;

            for (int col = 0; col < headers.Length; col++)
            {
                cells[0, col].PutValue(headers[col]);
                cells[0, col].SetStyle(headerStyle);
            }

            // Populate data rows (rows 1‑5)
            for (int row = 1; row <= 5; row++)
            {
                cells[row, 0].PutValue(row);                     // ID
                cells[row, 1].PutValue($"Item {row}");           // Name
                cells[row, 2].PutValue(row * 10);                // Quantity
                cells[row, 3].PutValue(row * 2.5);               // Price
                cells[row, 4].Formula = $"=C{row + 1}*D{row + 1}"; // Total formula

                // Apply a distinct style only to the first data row (row 1)
                if (row == 1)
                {
                    Style firstDataStyle = workbook.CreateStyle();
                    firstDataStyle.Font.Color = Color.Blue;
                    firstDataStyle.ForegroundColor = Color.LightYellow;
                    firstDataStyle.Pattern = BackgroundType.Solid;

                    for (int col = 0; col < headers.Length; col++)
                    {
                        cells[row, col].SetStyle(firstDataStyle);
                    }
                }
            }

            // Add a table that covers the whole data range (including header)
            ListObjectCollection tables = worksheet.ListObjects;
            int tableIndex = tables.Add(0, 0, 5, headers.Length - 1, true);
            ListObject table = tables[tableIndex];
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // Configure TableToRangeOptions to retain formatting only for header and first data row
            TableToRangeOptions options = new TableToRangeOptions
            {
                // Zero‑based row index: 0 = header, 1 = first data row
                LastRow = 1
            };

            // Convert the table to a range using the specified options
            table.ConvertToRange(options);

            // Save the workbook
            string outputPath = "TableToRange_LastRowDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}