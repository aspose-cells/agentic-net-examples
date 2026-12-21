// Title: Auto‑fit row height for merged cells with AutoFitMergedCellsType in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells auto fit row height when cells are merged | How to use AutoFitMergedCellsType each line in Aspose.Cells | AutoFitRow merged cells option Aspose.Cells .NET example | Set AutoFitterOptions to include merged cells in Aspose.Cells | Adjust row height for wrapped text in merged cells using Aspose.Cells C# | Aspose.Cells AutoFitRow with AutoFitMergedCells true sample code
// Tags: AutoFitRow handling merged cells Aspose.Cells | AutoFitMergedCellsType each line usage | AutoFitterOptions for merged rows | row height auto‑fit wrapped text Aspose.Cells | C# Aspose.Cells merged cell autofit sample

using System;
using Aspose.Cells;

// The example creates a workbook, merges cells A1:C1, enables text wrapping, configures AutoFitterOptions with AutoFitMergedCells set to true and AutoFitMergedCellsType set to EachLine, then auto‑fits the height of the merged row and a wrapped‑text row before saving the file.
class Program
{
    static void Main()
    {
        // Path to output Excel file
        const string outputPath = "AutoFitMergedRowsDemo.xlsx";

        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Prepare data with merged cells
            // ------------------------------------------------------------
            // Merge cells A1:C1 (row 0, columns 0-2)
            sheet.Cells.Merge(0, 0, 1, 3);

            // Put a long text into the merged area
            sheet.Cells["A1"].PutValue("This is a very long piece of text that should be wrapped across multiple lines when the row height is auto‑fitted. It demonstrates how merged cells are handled.");

            // Enable text wrapping for the merged cell
            Style mergedStyle = sheet.Cells["A1"].GetStyle();
            mergedStyle.IsTextWrapped = true;
            sheet.Cells["A1"].SetStyle(mergedStyle);

            // Add another normal (non‑merged) row for comparison
            sheet.Cells["A2"].PutValue("Normal row with short text");
            sheet.Cells["A3"].PutValue("Another normal row with a longer text that will also be wrapped because we will enable wrapping on this cell as well.");
            Style styleA3 = sheet.Cells["A3"].GetStyle();
            styleA3.IsTextWrapped = true;
            sheet.Cells["A3"].SetStyle(styleA3);

            // ------------------------------------------------------------
            // 2. Configure AutoFitterOptions to handle merged cells
            // ------------------------------------------------------------
            AutoFitterOptions options = new AutoFitterOptions
            {
                // Ensure merged cells are considered during autofit
                AutoFitMergedCells = true,

                // Specify how merged cells are measured – each line of the merged area
                AutoFitMergedCellsType = AutoFitMergedCellsType.EachLine,

                // Do not ignore hidden rows/columns
                IgnoreHidden = false,

                // Apply autofit to all rows (not only those marked as AutoFit)
                OnlyAuto = false
            };

            // ------------------------------------------------------------
            // 3. Auto‑fit rows that contain merged cells
            // ------------------------------------------------------------
            // Auto‑fit the first row (index 0) which contains the merged cells A1:C1
            sheet.AutoFitRow(0, 0, 2, options);

            // Auto‑fit the third row (index 2) which contains wrapped text but is not merged
            sheet.AutoFitRow(2, 0, 0, options);

            // ------------------------------------------------------------
            // 4. Output the resulting row heights to console
            // ------------------------------------------------------------
            Console.WriteLine($"Row 1 (merged cells) height after AutoFit: {sheet.Cells.GetRowHeight(0)}");
            Console.WriteLine($"Row 3 (wrapped text) height after AutoFit: {sheet.Cells.GetRowHeight(2)}");

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
