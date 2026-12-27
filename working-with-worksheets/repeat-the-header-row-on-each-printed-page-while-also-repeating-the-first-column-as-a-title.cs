using System;
using Aspose.Cells;

namespace RepeatHeadersAndFirstColumn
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
                sheet.Name = "Data";

                // Populate sample data (header + many rows)
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Quantity");
                cells["D1"].PutValue("Price");
                cells["E1"].PutValue("Total");

                // Fill 200 rows of sample data
                for (int i = 2; i <= 201; i++)
                {
                    cells[$"A{i}"].PutValue(i - 1);
                    cells[$"B{i}"].PutValue($"Item {i - 1}");
                    cells[$"C{i}"].PutValue((i - 1) * 2);
                    cells[$"D{i}"].PutValue(5.0 + (i - 1) * 0.1);
                    cells[$"E{i}"].Formula = $"=C{i}*D{i}";
                }

                // Calculate formulas so that totals are populated
                workbook.CalculateFormula();

                // Set page setup to repeat the first row (header) on each printed page
                // and repeat the first column (ID) as a title on each printed page
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.PrintTitleRows = "1:1";   // repeat row 1
                pageSetup.PrintTitleColumns = "A:A"; // repeat column A

                // Optional: define a print area that covers all used cells
                string lastCellAddress = cells[cells.MaxDataRow, cells.MaxDataColumn].Name;
                pageSetup.PrintArea = $"A1:{lastCellAddress}";

                // Set orientation and fit to page for demonstration
                pageSetup.Orientation = PageOrientationType.Portrait;
                pageSetup.FitToPagesWide = 1;
                pageSetup.FitToPagesTall = 0; // let it span as many pages tall as needed

                // Save the workbook
                string outputPath = "RepeatedHeadersAndFirstColumn.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Header row (row 1) and first column (column A) will repeat on each printed page.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}