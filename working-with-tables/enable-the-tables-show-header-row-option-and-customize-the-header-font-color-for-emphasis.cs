using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

// Alias to avoid conflict with System.Range (C# 8+)
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsTableHeaderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                string outputPath = "TableHeaderDemo.xlsx";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data (including header row)
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherries");
                sheet.Cells["B4"].PutValue(60);

                // Define the range for the table (including header row)
                int firstRow = 0;          // zero‑based index, row 1 in Excel
                int firstColumn = 0;       // column A
                int totalRows = 5;         // 4 data rows + 1 header row
                int totalColumns = 2;      // columns A and B

                // Add a ListObject (table) to the worksheet.
                // The last parameter 'hasHeaders' indicates that the first row contains column names.
                int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Ensure the header row is visible
                table.ShowHeaderRow = true;

                // Create a style for the header row font
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.Color = Color.DarkBlue;   // Emphasis color
                headerStyle.Font.Size = 12;
                headerStyle.Font.IsBold = true;

                // Define which style attributes to apply (only font color, size and boldness)
                StyleFlag styleFlag = new StyleFlag
                {
                    FontColor = true,
                    FontSize = true,
                    FontBold = true
                };

                // Apply the style to the header row range of the table
                // Header row range is the first row of the table area
                AsposeRange headerRange = sheet.Cells.CreateRange(firstRow, firstColumn, 1, totalColumns);
                headerRange.ApplyStyle(headerStyle, styleFlag);

                // Optional: set a built‑in table style for the rest of the table
                table.TableStyleType = TableStyleType.TableStyleMedium9;

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}