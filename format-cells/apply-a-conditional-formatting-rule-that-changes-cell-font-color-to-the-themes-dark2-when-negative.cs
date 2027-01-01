// Title: Apply Aspose.Cells for .NET conditional formatting to color negative numbers with the workbook’s Dark2 theme font
// Common Searches: Aspose.Cells C# set font color to Dark2 for cells with values less than zero | Conditional formatting negative numbers using theme color in Aspose.Cells .NET | Create a conditional formatting rule for range A1:A5 that changes font color when value < 0 in C# | Use GetThemeColor Accent2 in Aspose.Cells to highlight negative values | Aspose.Cells example: apply theme‑based font style to negative numbers
// Tags: conditional formatting negative values Aspose.Cells | theme color font style Aspose.Cells | GetThemeColor Accent2 usage .NET | apply conditional format to range A1:A5 C# | Excel workbook conditional formatting Aspose.Cells

using System;
using Aspose.Cells;

namespace ConditionalFormattingDemo
{
    // The C# program creates a new workbook, writes sample numbers (including negatives) to cells A1 through A5, and adds a conditional formatting rule for that range. The rule triggers when a cell value is less than zero and changes the font color to the workbook's Dark2 theme color by using GetThemeColor(Accent2). The workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output file
            const string outputPath = "ConditionalFormatting_Dark2_Negative.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate some sample data (including negative numbers)
                double[] sampleValues = { 120.5, -45.3, 78.0, -10.0, 55.2 };
                for (int i = 0; i < sampleValues.Length; i++)
                {
                    cells[i, 0].PutValue(sampleValues[i]); // Column A
                }

                // ------------------------------------------------------------
                // Add a conditional formatting rule:
                //   - Applies to the range A1:A5
                //   - Condition: cell value < 0 (negative)
                //   - Action: change the font color to the theme's Dark2 color
                // ------------------------------------------------------------

                // 1. Create a ConditionalFormattings collection entry
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

                // 2. Define the area the rule applies to (A1:A5)
                CellArea area = new CellArea
                {
                    StartRow = 0,
                    EndRow = sampleValues.Length - 1,
                    StartColumn = 0,
                    EndColumn = 0
                };
                cfCollection.AddArea(area);

                // 3. Add a condition of type CellValue
                int conditionIndex = cfCollection.AddCondition(FormatConditionType.CellValue);
                FormatCondition condition = cfCollection[conditionIndex];

                // 4. Set the operator and formula (less than 0)
                condition.Operator = OperatorType.LessThan;
                condition.Formula1 = "0";

                // 5. Create a style that uses a theme color (Accent2 approximates Dark2)
                Style style = workbook.CreateStyle();
                style.Font.Color = workbook.GetThemeColor(ThemeColorType.Accent2);

                // 6. Assign the style to the condition
                condition.Style = style;

                // Optional: ensure the rule does not stop processing other rules
                condition.StopIfTrue = false;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Conditional formatting applied: negative numbers have font color set to the theme's Dark2 (approximated by Accent2).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
