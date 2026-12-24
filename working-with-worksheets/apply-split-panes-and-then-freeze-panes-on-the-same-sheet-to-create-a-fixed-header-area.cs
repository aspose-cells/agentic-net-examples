using System;
using Aspose.Cells;

namespace SplitAndFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate header row
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                // Populate sample data (50 rows)
                for (int i = 0; i < 50; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    sheet.Cells[$"A{row}"].PutValue(i + 1);
                    sheet.Cells[$"B{row}"].PutValue($"Item {i + 1}");
                    sheet.Cells[$"C{row}"].PutValue((i + 1) * 10);
                    sheet.Cells[$"D{row}"].PutValue(Math.Round((i + 1) * 1.23, 2));
                }

                // Split the worksheet window. This creates two panes.
                // The split position is based on the current scroll position.
                // Since we haven't scrolled, the split will be at the default location.
                sheet.Split();

                // Freeze the top header row so it stays visible while scrolling.
                // FreezePanes(cellName, freezedRows, freezedColumns)
                // "A2" means the split line is just below row 1.
                sheet.FreezePanes("A2", 1, 0);

                // Save the workbook
                string outputPath = "SplitAndFreeze.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The worksheet now has a split window and a frozen header row.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}