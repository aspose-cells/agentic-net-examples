// Title: Apply expression‑based conditional formatting in C# with Aspose.Cells to highlight rows where profit margin exceeds 20 %
// Common Searches: C# Aspose.Cells add conditional formatting to rows where (Revenue - Cost)/Revenue > 0.2 | How to highlight Excel rows with profit margin over 20% using Aspose.Cells .NET | Expression‑based conditional formatting for profit margin in Aspose.Cells C# example | Set background color for rows meeting profit margin criteria with Aspose.Cells | Aspose.Cells conditional formatting based on calculated column values in .NET
// Tags: expression conditional formatting Aspose.Cells C# | highlight rows profit margin Aspose.Cells | apply style to Excel rows using Aspose.Cells | conditional formatting formula based .NET | profit margin conditional formatting Excel C#

using System;
using System.Drawing;
using Aspose.Cells;

// The C# program loads an Excel workbook, determines the data range, creates a conditional formatting collection covering all data rows, adds an expression condition with the formula "(($B2-$A2)/$B2)>0.2" to detect profit margins greater than 20 %, applies a LightGreen background and bold black font to matching rows, and saves the modified workbook as a new file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "ProfitData.xlsx";
        string outputPath = "ProfitData_Formatted.xlsx";

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Determine the used range (assumes first row is header)
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            if (maxRow < 1)
            {
                Console.WriteLine("The worksheet does not contain data rows to evaluate.");
                return;
            }

            // Add a new conditional formatting collection
            int cfIndex = sheet.ConditionalFormattings.Add();
            FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

            // Define the area to which the formatting will be applied (all rows with data)
            CellArea area = new CellArea
            {
                StartRow = 1,          // start after header (row index 1 = Excel row 2)
                EndRow = maxRow,
                StartColumn = 0,
                EndColumn = maxCol
            };
            cfCollection.AddArea(area);

            // Add an expression‑based condition
            int conditionIndex = cfCollection.AddCondition(FormatConditionType.Expression);
            FormatCondition condition = cfCollection[conditionIndex];

            // Formula: (Revenue - Cost) / Revenue > 0.2
            // Assuming column A = Cost, column B = Revenue.
            // Use absolute column references ($A, $B) and relative row reference (2) so it works for each row.
            condition.Formula1 = "=(($B2-$A2)/$B2)>0.2";

            // Define the formatting style
            Style style = condition.Style;
            style.BackgroundColor = Color.LightGreen;
            style.Font.Color = Color.Black;
            style.Font.IsBold = true;

            // Save the workbook with the new conditional formatting
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Conditional formatting applied successfully. Saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
