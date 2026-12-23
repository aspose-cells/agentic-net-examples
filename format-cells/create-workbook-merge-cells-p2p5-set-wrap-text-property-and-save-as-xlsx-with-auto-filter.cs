using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // -------------------------------------------------
        // 1. Merge cells P2:P5 (column P = index 15, rows 2-5)
        // -------------------------------------------------
        // Merge starting at row 2 (index 1), column P (index 15), spanning 4 rows and 1 column
        worksheet.Cells.Merge(1, 15, 4, 1);

        // -------------------------------------------------
        // 2. Set wrap text property for the merged cell
        // -------------------------------------------------
        Style wrapStyle = workbook.CreateStyle();
        wrapStyle.IsTextWrapped = true;               // Enable text wrapping
        // Apply the style to the top‑left cell of the merged range (P2)
        worksheet.Cells["P2"].SetStyle(wrapStyle);

        // Optionally put some long text to demonstrate wrapping
        worksheet.Cells["P2"].PutValue("This is a long piece of text that should wrap inside the merged cells P2:P5.");

        // -------------------------------------------------
        // 3. Add sample data and apply an AutoFilter
        // -------------------------------------------------
        // Populate a small table (A1:B5) to have something to filter
        worksheet.Cells["A1"].PutValue("Item");
        worksheet.Cells["B1"].PutValue("Category");
        worksheet.Cells["A2"].PutValue("Laptop");
        worksheet.Cells["B2"].PutValue("Electronics");
        worksheet.Cells["A3"].PutValue("Shirt");
        worksheet.Cells["B3"].PutValue("Clothing");
        worksheet.Cells["A4"].PutValue("Phone");
        worksheet.Cells["B4"].PutValue("Electronics");
        worksheet.Cells["A5"].PutValue("Pants");
        worksheet.Cells["B5"].PutValue("Clothing");

        // Apply AutoFilter to the range containing the table
        worksheet.AutoFilter.Range = "A1:B5";

        // -------------------------------------------------
        // 4. Save the workbook as XLSX
        // -------------------------------------------------
        string outputPath = "MergedWrapAutoFilter.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}