using System;
using Aspose.Cells;

namespace FreezeAndExportXlsm
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                for (int i = 2; i <= 10; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue(i - 1);
                    sheet.Cells[$"B{i}"].PutValue($"Item {i - 1}");
                    sheet.Cells[$"C{i}"].PutValue(10 * (i - 1));
                    sheet.Cells[$"D{i}"].PutValue(1.5 * (i - 1));
                }

                // Freeze the first column (A) so that it stays visible while scrolling horizontally.
                // FreezePanes(string cellName, int freezedRows, int freezedColumns)
                // Using cell "B1" as the top‑left cell of the unfrozen pane freezes column A.
                sheet.FreezePanes("B1", 0, 1);

                // Optionally, you can also freeze the header row together with the column:
                // sheet.FreezePanes("B2", 1, 1); // freezes row 1 and column A

                // Save the workbook as a macro‑enabled XLSM file.
                // Even without VBA code, the file will be saved in XLSM format.
                string outputPath = "FrozenColumnsDemo.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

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