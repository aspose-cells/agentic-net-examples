using System;
using System.Drawing;
using Aspose.Cells;

namespace HeaderBorderFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate header row and some sample data
                // -------------------------------------------------
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Department");
                worksheet.Cells["D1"].PutValue("Salary");

                for (int i = 2; i <= 6; i++)
                {
                    worksheet.Cells[$"A{i}"].PutValue(i - 1);
                    worksheet.Cells[$"B{i}"].PutValue($"Employee {i - 1}");
                    worksheet.Cells[$"C{i}"].PutValue("Sales");
                    worksheet.Cells[$"D{i}"].PutValue(3000 + (i - 2) * 500);
                }

                // -------------------------------------------------
                // 2. Apply a thin black border around the header range (A1:D1)
                // -------------------------------------------------
                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A1:D1");

                // Create a new style and configure its borders
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                headerStyle.Borders[BorderType.TopBorder].Color = Color.Black;

                headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                headerStyle.Borders[BorderType.BottomBorder].Color = Color.Black;

                headerStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                headerStyle.Borders[BorderType.LeftBorder].Color = Color.Black;

                headerStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                headerStyle.Borders[BorderType.RightBorder].Color = Color.Black;

                // Apply the style to the range
                headerRange.SetStyle(headerStyle);

                // -------------------------------------------------
                // 3. Freeze the header row so that the border stays visible while scrolling
                // -------------------------------------------------
                // Freeze the first row (row index 1) and no columns.
                worksheet.FreezePanes(1, 0, 1, 0);

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "HeaderBorderFreeze.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Header row has a thin black border and is frozen.");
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