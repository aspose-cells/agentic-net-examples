using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the input workbook. Change as needed.
        const string inputPath = "Input.xlsx";
        const string outputPath = "Output_ConditionalFormatting.xlsx";

        Workbook workbook = null;

        try
        {
            // Try to load an existing workbook; if it does not exist, create a new one with sample data.
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate column F (index 5) with sample numeric values.
                for (int row = 0; row < 20; row++)
                {
                    double value = (row + 1) * 250; // 250, 500, 750, ... 5000
                    cells[row, 5].PutValue(value);
                }

                // Save the sample workbook so the user can see the source data.
                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook \"{inputPath}\" with data in column F.");
            }

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells worksheetCells = worksheet.Cells;

            // Define the range that covers the entire column F (from row 0 to the last used row).
            int lastRow = worksheetCells.MaxDataRow; // ensures we only format rows that have data
            if (lastRow < 0) lastRow = 0; // handle empty sheet

            // Create a CellArea for column F.
            CellArea area = new CellArea
            {
                StartRow = 0,
                EndRow = lastRow,
                StartColumn = 5, // Column F (0‑based index)
                EndColumn = 5
            };

            // Add a new Conditional Formatting collection to the worksheet.
            int cfIndex = worksheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];
            cfCollection.AddArea(area);

            // Add a condition: cell value greater than 1000.
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Operator = OperatorType.GreaterThan;
            condition.Formula1 = "1000";

            // Define the style to apply (e.g., light yellow background).
            Style style = workbook.CreateStyle();
            style.ForegroundColor = Color.LightYellow;
            style.Pattern = BackgroundType.Solid;
            condition.Style = style;

            // Recalculate formulas (not strictly needed here but good practice).
            workbook.CalculateFormula();

            // Save the workbook with conditional formatting applied.
            workbook.Save(outputPath);
            Console.WriteLine($"Conditional formatting applied. Saved workbook as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}