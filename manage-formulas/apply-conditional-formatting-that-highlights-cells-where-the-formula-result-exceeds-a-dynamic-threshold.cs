// Title: Apply expression‑based conditional formatting with Aspose.Cells for .NET to highlight totals that exceed a user‑defined threshold in an Excel workbook
// Common Searches: Aspose.Cells C# apply conditional formatting based on another cell value | highlight Excel cells where a formula result is greater than a dynamic threshold using Aspose.Cells | C# expression conditional formatting referencing D2 in Aspose.Cells | how to set up conditional formatting for a column with a formula result in Aspose.Cells .NET | apply yellow background and red bold font to totals exceeding a threshold in an Aspose.Cells workbook
// Tags: expression conditional formatting Aspose.Cells .NET | conditional formatting with cell reference Aspose.Cells | highlight totals exceeding threshold Excel C# | style applied to conditional format Aspose.Cells | dynamic threshold formatting Aspose.Cells workbook

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, populates item data, calculates total values with a formula, stores a user‑editable threshold in cell D2, evaluates all formulas, and then adds an expression‑based conditional formatting rule to the Total column (E2:E6). Cells whose total exceeds the threshold are highlighted with a yellow background and red bold font, and the workbook is saved as an .xlsx file.
class Program
{
    static void Main()
    {
        const string outputPath = "ConditionalFormattingDemo.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate sample data and a formula column
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Unit Price");
            cells["D1"].PutValue("Threshold"); // Dynamic threshold label
            cells["E1"].PutValue("Total");    // Formula result column

            string[] items = { "Apple", "Orange", "Banana", "Grape", "Mango" };
            double[] quantities = { 10, 5, 12, 8, 7 };
            double[] unitPrices = { 1.2, 0.9, 0.5, 2.0, 1.5 };

            for (int i = 0; i < items.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (1‑based)
                cells[$"A{row}"].PutValue(items[i]);
                cells[$"B{row}"].PutValue(quantities[i]);
                cells[$"C{row}"].PutValue(unitPrices[i]);
                cells[$"E{row}"].Formula = $"=B{row}*C{row}";
            }

            // 3. Define a dynamic threshold in D2 (users can change this later)
            cells["D2"].PutValue(8.0);

            // 4. Calculate formulas so that totals are available for formatting
            workbook.CalculateFormula();

            // 5. Apply conditional formatting to the Total column (E2:E6)
            int firstRow = 1;   // zero‑based index (row 2 in Excel)
            int firstCol = 4;   // column E (zero‑based)
            int totalRows = items.Length;
            int lastRow = firstRow + totalRows - 1;

            // Define the cell area for the target range
            CellArea targetArea = new CellArea
            {
                StartRow = firstRow,
                StartColumn = firstCol,
                EndRow = lastRow,
                EndColumn = firstCol
            };

            // Add a new conditional formatting entry
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection fcc = sheet.ConditionalFormattings[cfIndex];
            fcc.AddArea(targetArea);

            // Add an expression‑based condition: highlight when total > threshold in D2
            int conditionIndex = fcc.AddCondition(FormatConditionType.Expression);
            FormatCondition condition = fcc[conditionIndex];
            condition.Formula1 = "E2>$D$2"; // Excel will adjust the row for each cell

            // Define the style to apply when the condition is true
            Style style = workbook.CreateStyle();
            style.ForegroundColor = Color.Yellow;
            style.Pattern = BackgroundType.Solid;
            style.Font.Color = Color.Red;
            style.Font.IsBold = true;
            condition.Style = style;

            // 6. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("Cells in column E with totals greater than the threshold in D2 are highlighted.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
