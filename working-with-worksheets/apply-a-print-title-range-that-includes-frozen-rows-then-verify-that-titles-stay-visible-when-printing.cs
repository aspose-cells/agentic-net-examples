using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string excelPath = "PrintTitleWithFreeze.xlsx";
        const string pdfPath = "PrintTitleWithFreeze.pdf";

        // -----------------------------------------------------------------
        // 1. Create workbook, populate data, set freeze panes and print titles
        // -----------------------------------------------------------------
        try
        {
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Header rows
            sheet.Cells["A1"].PutValue("Product ID");
            sheet.Cells["B1"].PutValue("Product Name");
            sheet.Cells["C1"].PutValue("Category");
            sheet.Cells["D1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("001");
            sheet.Cells["B2"].PutValue("Apple");
            sheet.Cells["C2"].PutValue("Fruit");
            sheet.Cells["D2"].PutValue(1.20);

            // Data rows (200 rows)
            for (int i = 3; i <= 202; i++)
            {
                int rowIndex = i - 1; // zero‑based index
                sheet.Cells[rowIndex, 0].PutValue($"ID{(i - 2):D3}");
                sheet.Cells[rowIndex, 1].PutValue($"Item {(i - 2)}");
                sheet.Cells[rowIndex, 2].PutValue("Category " + ((i - 2) % 5 + 1));
                sheet.Cells[rowIndex, 3].PutValue(Math.Round(0.5 + (i - 2) * 0.1, 2));
            }

            // Freeze first two rows (rows 1‑2)
            // FreezePanes(row, column, freezableRows, freezableColumns)
            sheet.FreezePanes(2, 0, 2, 0);

            // Set print title rows (repeat on each printed page)
            sheet.PageSetup.PrintTitleRows = "1:2";

            // Optional: define print area covering all data
            sheet.PageSetup.PrintArea = "A1:D202";

            // Save workbook
            workbook.Save(excelPath);
            Console.WriteLine($"Workbook saved to '{excelPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during workbook creation:");
            Console.WriteLine(ex);
            return;
        }

        // -----------------------------------------------------------------
        // 2. Verify that the print title rows are stored correctly
        // -----------------------------------------------------------------
        try
        {
            if (!File.Exists(excelPath))
                throw new FileNotFoundException($"File '{excelPath}' not found.");

            Workbook verifyWb = new Workbook(excelPath);
            Worksheet verifySheet = verifyWb.Worksheets[0];

            string titleRows = verifySheet.PageSetup.PrintTitleRows;
            if (titleRows != "1:2")
                throw new InvalidOperationException($"PrintTitleRows expected '1:2' but found '{titleRows}'.");

            Console.WriteLine("Verification passed: PrintTitleRows is correctly set.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Verification error:");
            Console.WriteLine(ex);
            return;
        }

        // -----------------------------------------------------------------
        // 3. Export the worksheet to PDF (print titles are respected automatically)
        // -----------------------------------------------------------------
        try
        {
            if (!File.Exists(excelPath))
                throw new FileNotFoundException($"File '{excelPath}' not found.");

            Workbook pdfWb = new Workbook(excelPath);
            pdfWb.Save(pdfPath, SaveFormat.Pdf);
            Console.WriteLine($"PDF generated at '{pdfPath}'. The title rows should appear on each page.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during PDF generation:");
            Console.WriteLine(ex);
        }
    }
}