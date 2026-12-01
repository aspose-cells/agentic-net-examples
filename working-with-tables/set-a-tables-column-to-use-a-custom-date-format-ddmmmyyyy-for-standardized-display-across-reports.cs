// Title: How to apply a custom 'dd-MMM-yyyy' date format to a ListObject column in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set custom date format for table column | Apply dd-MMM-yyyy format to ListObject column using Aspose.Cells .NET | Style a date column in an Excel table with Aspose.Cells | Create and format date column in Aspose.Cells workbook programmatically | Set custom date style for table data body range Aspose.Cells C#
// Tags: Aspose.Cells table column style | Excel table date formatting .NET | Apply date style to range | dd-MMM-yyyy workbook style | SetStyle for table data range

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject, ListColumn, TableStyleType

namespace SetCustomDateFormat
{
    // The example creates a workbook, adds sample data, converts the range into a ListObject table, defines a style with the custom date format "dd-MMM-yyyy", applies this style to the first column's data body range, and saves the file as FormattedTable.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "FormattedTable.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data (Date column + some numeric values)
                sheet.Cells["A1"].PutValue("OrderDate");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue(new DateTime(2023, 1, 15));
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(25.5);

                sheet.Cells["A3"].PutValue(new DateTime(2023, 2, 5));
                sheet.Cells["B3"].PutValue(7);
                sheet.Cells["C3"].PutValue(30.0);

                sheet.Cells["A4"].PutValue(new DateTime(2023, 3, 22));
                sheet.Cells["B4"].PutValue(12);
                sheet.Cells["C4"].PutValue(22.75);

                // 3. Convert the range into a table (ListObject)
                int firstRow = 0;          // zero‑based index
                int firstColumn = 0;
                int totalRows = 4;
                int totalColumns = 3;

                int tableIndex = sheet.ListObjects.Add(
                    firstRow,
                    firstColumn,
                    firstRow + totalRows - 1,
                    firstColumn + totalColumns - 1,
                    true);
                ListObject table = sheet.ListObjects[tableIndex];
                table.DisplayName = "Orders";
                table.ShowTableStyleFirstColumn = false;
                table.ShowTableStyleLastColumn = false;
                table.TableStyleType = TableStyleType.TableStyleMedium9; // built‑in style

                // 4. Create a style with the required custom date format
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "dd-MMM-yyyy"; // e.g., 15-Jan-2023

                // 5. Apply the style to the data body range of the first column
                // Use Cells.CreateRange to avoid ambiguous Range type and version differences
                Aspose.Cells.Range firstColumnRange = sheet.Cells.CreateRange(
                    firstRow + 1,          // start after header row
                    firstColumn,
                    totalRows - 1,         // number of data rows
                    1);                    // single column
                firstColumnRange.SetStyle(dateStyle);

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors – do not hide failures
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
