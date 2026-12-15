// Title: Auto‑fit a single worksheet row based on wrapped text using Worksheet.AutoFitRow in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells auto fit row height after enabling text wrap | How to adjust Excel row height programmatically with Worksheet.AutoFitRow | Example of auto‑fitting a specific row in a .NET workbook using Aspose.Cells | Set initial row height then auto‑fit based on long wrapped text in Aspose.Cells | Save Excel file after auto‑fitting row height with Aspose.Cells C#
// Tags: Worksheet.AutoFitRow row height adjustment | text wrap handling in Aspose.Cells rows | C# set row height before auto‑fit Aspose.Cells | export workbook to Xlsx with Aspose.Cells | adjust single row height programmatically Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, inserts a long string into cell A1, enables text wrapping, sets an initial row height, calls Worksheet.AutoFitRow(0) to automatically resize the first row based on the wrapped content, prints the height before and after the operation, and saves the workbook as AutoFitRowDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Put a long text into cell A1 and enable text wrapping
            Cell cell = worksheet.Cells["A1"];
            cell.PutValue("LOOOOOOOOOOOOOOOOOONG TEEEEEEEEEEXT");
            Style style = cell.GetStyle();
            style.IsTextWrapped = true;
            cell.SetStyle(style);

            // Set an initial row height so the change is visible
            worksheet.Cells.Rows[0].Height = 15;
            Console.WriteLine($"Row height before AutoFitRow: {worksheet.Cells.Rows[0].Height}");

            // Auto‑fit the first row (row index 0)
            worksheet.AutoFitRow(0);

            Console.WriteLine($"Row height after AutoFitRow: {worksheet.Cells.Rows[0].Height}");

            // Save the workbook
            string outputFile = "AutoFitRowDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputFile}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
