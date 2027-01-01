// Title: Check that conditional formatting remains active after changing an Excel theme with Aspose.Cells for .NET
// Common Searches: Aspose.Cells verify conditional formatting after SetThemeColor in C# | C# code to test conditional formatting persistence when applying a new workbook theme | How to ensure conditional formatting rules are not lost after changing theme colors with Aspose.Cells | Validate conditional formatting after modifying theme accent colors using Aspose.Cells .NET | Aspose.Cells example for checking conditional formatting after theme change
// Tags: conditional formatting persistence after theme modification | Aspose.Cells SetThemeColor API example | C# above average conditional formatting rule | validate conditional formatting with workbook.CalculateFormula | xlsx workbook theme color change Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ConditionalFormattingThemeValidation
{
    // The sample creates an XLSX workbook, adds an AboveAverage conditional formatting rule that highlights cells in yellow, confirms the rule works, changes an accent color via Workbook.SetThemeColor, recalculates formulas, and then re‑checks that the same cells are still highlighted, demonstrating that conditional formatting remains functional after a theme change.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ConditionalFormattingAfterTheme.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Value");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(20);
                cells["A4"].PutValue("Banana");
                cells["B4"].PutValue(30);
                cells["A5"].PutValue("Grape");
                cells["B5"].PutValue(40);

                // ------------------------------------------------------------
                // 2. Add a conditional formatting rule (Above Average)
                // ------------------------------------------------------------
                int cfIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection cfCollection = sheet.ConditionalFormattings[cfIndex];

                CellArea area = new CellArea
                {
                    StartRow = 1,   // B2 (zero‑based)
                    EndRow = 4,     // B5
                    StartColumn = 1,
                    EndColumn = 1
                };
                cfCollection.AddArea(area);

                int conditionIndex = cfCollection.AddCondition(FormatConditionType.AboveAverage);
                FormatCondition condition = cfCollection[conditionIndex];

                Style style = workbook.CreateStyle();
                style.BackgroundColor = Color.Yellow;
                condition.Style = style;

                // ------------------------------------------------------------
                // 3. Verify the rule works before applying a new theme
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                bool beforeThemeValid = IsCellHighlighted(cells["B4"], Color.Yellow) &&
                                        IsCellHighlighted(cells["B5"], Color.Yellow) &&
                                        !IsCellHighlighted(cells["B2"], Color.Yellow) &&
                                        !IsCellHighlighted(cells["B3"], Color.Yellow);

                Console.WriteLine("Conditional formatting before theme applied: " + (beforeThemeValid ? "PASS" : "FAIL"));

                // ------------------------------------------------------------
                // 4. Apply a new theme (change a theme color)
                // ------------------------------------------------------------
                try
                {
                    // Change one of the theme accent colors to simulate applying a new theme
                    workbook.SetThemeColor(ThemeColorType.Accent1, Color.LightBlue);
                    Console.WriteLine("Theme color changed successfully.");
                }
                catch (Exception themeEx)
                {
                    Console.WriteLine("Failed to change theme color: " + themeEx.Message);
                }

                // ------------------------------------------------------------
                // 5. Re‑calculate and validate that conditional formatting still works
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                bool afterThemeValid = IsCellHighlighted(cells["B4"], Color.Yellow) &&
                                       IsCellHighlighted(cells["B5"], Color.Yellow) &&
                                       !IsCellHighlighted(cells["B2"], Color.Yellow) &&
                                       !IsCellHighlighted(cells["B3"], Color.Yellow);

                Console.WriteLine("Conditional formatting after theme applied: " + (afterThemeValid ? "PASS" : "FAIL"));

                // ------------------------------------------------------------
                // 6. Save the workbook for visual inspection (optional)
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error: " + ex.Message);
            }
        }

        private static bool IsCellHighlighted(Cell cell, Color expectedColor)
        {
            // Get the effective style after conditional formatting
            Style effectiveStyle = cell.GetStyle();
            return effectiveStyle.BackgroundColor.ToArgb() == expectedColor.ToArgb();
        }
    }
}
