using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Report";

            // Populate the worksheet with a header row and sample data
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["C1"].PutValue("Amount");

            for (int i = 2; i <= 101; i++) // rows 2‑101 contain data
            {
                sheet.Cells[i, 0].PutValue(i - 1);                     // ID
                sheet.Cells[i, 1].PutValue($"Item {i - 1}");          // Name
                sheet.Cells[i, 2].PutValue((i - 1) * 10);             // Amount
            }

            // ------------------------------------------------------------
            // 1. Define the print area to include the header row and all data rows
            // ------------------------------------------------------------
            sheet.PageSetup.PrintArea = "A1:C101";

            // ------------------------------------------------------------
            // 2. Set the header row to repeat on each printed page
            // ------------------------------------------------------------
            sheet.PageSetup.PrintTitleRows = "$1:$1";

            // ------------------------------------------------------------
            // 3. Freeze the header row so it stays visible while scrolling in the UI
            // ------------------------------------------------------------
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Row index is 1‑based; passing 2 freezes the first row.
            sheet.FreezePanes(2, 0, 1, 0);

            // Optional: set the view to Page Layout to see the print‑area effect directly in the UI
            sheet.ViewType = ViewType.PageLayoutView;

            // Save the workbook
            string outputPath = "PrintAreaAndFreezeDemo.xlsx";

            // Ensure the directory exists (prevents FileNotFoundException on save)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}