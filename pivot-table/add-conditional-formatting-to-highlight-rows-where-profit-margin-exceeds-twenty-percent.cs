// Title: How to use Aspose.Cells for .NET to add conditional formatting that highlights rows with profit margin over 20%
// Common Searches: Aspose.Cells C# apply conditional formatting to entire rows based on profit margin column | C# code to highlight rows where profit margin > 0.2 using Aspose.Cells | Create expression‑based conditional formatting rule in Aspose.Cells for an Excel workbook | Set row background color with Aspose.Cells when a numeric column exceeds a threshold | Conditional formatting for a specific column in .NET Excel file using Aspose
// Tags: Aspose.Cells conditional formatting expression | highlight rows by column value C# | Excel row style based on numeric threshold | apply style to data range Aspose.Cells | dynamic formula for conditional formatting .NET

using System;
using Aspose.Cells;
using System.Drawing;

namespace ConditionalFormattingDemo
{
    // The example loads an Excel workbook, determines the used data range, adds a conditional formatting collection covering the whole sheet, and creates an expression‑type rule (e.g., =$C2>0.2) that highlights entire rows in light green when the profit‑margin column exceeds 20 %. The workbook is recalculated and saved to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "ProfitData.xlsx";
            string outputPath = "ProfitData_Formatted.xlsx";

            // Allow overriding paths via command‑line arguments
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine the used range (assumes data starts at row 1, column 0)
                int firstRow = 0; // zero‑based index (row 1 in Excel)
                int firstCol = 0; // column A
                int lastRow = cells.MaxDataRow;      // last row with data
                int lastCol = cells.MaxDataColumn;   // last column with data

                // Define the column that holds the profit margin (e.g., column C -> index 2)
                int profitMarginColumnIndex = 2; // change if your layout differs

                // Add a new conditional formatting collection
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

                // Define the area to which the rule applies (entire data rows)
                CellArea area = new CellArea
                {
                    StartRow = firstRow,
                    EndRow = lastRow,
                    StartColumn = firstCol,
                    EndColumn = lastCol
                };
                cfCollection.AddArea(area);

                // Add an expression‑type condition
                // The formula uses relative row reference; $ fixes the column, row is relative.
                // Example: =$C2>0.2  (C is column 3 in Excel, row 2 is the first data row)
                string formula = $"=${CellIndexToColumnLetter(profitMarginColumnIndex)}{firstRow + 2}>0.2";
                int conditionIndex = cfCollection.AddCondition(FormatConditionType.Expression);
                FormatCondition condition = cfCollection[conditionIndex];
                condition.Formula1 = formula;

                // Define the style to apply when the condition is true
                Style style = condition.Style;
                style.ForegroundColor = Color.LightGreen;
                style.Pattern = BackgroundType.Solid;

                // Recalculate formulas (if any) and save the result
                workbook.CalculateFormula();
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Conditional formatting applied successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Helper to convert zero‑based column index to Excel column letter (A, B, …, AA, AB, …)
        private static string CellIndexToColumnLetter(int columnIndex)
        {
            const int letters = 26;
            string columnLetter = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % letters;
                columnLetter = Convert.ToChar('A' + modulo) + columnLetter;
                dividend = (dividend - modulo) / letters;
            }

            return columnLetter;
        }
    }
}
