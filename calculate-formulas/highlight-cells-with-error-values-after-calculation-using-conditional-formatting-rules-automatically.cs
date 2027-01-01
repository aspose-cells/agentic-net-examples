// Title: Automatically highlight Excel cells that contain formula errors using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# highlight cells that return #DIV/0! after CalculateFormula | How to apply conditional formatting for error values in an Excel workbook with Aspose.Cells | Create a ContainsErrors conditional format rule in C# to mark #REF! and #N/A cells | Programmatically detect and color Excel error cells using Aspose.Cells .NET API | Add worksheet‑wide error highlighting after formula evaluation with Aspose.Cells
// Tags: containserrors conditional format Aspose.Cells | error cell highlighting Excel .NET | calculateformula then apply formatting C# | auto detect #div/0 #ref #n/a Aspose | worksheet‑wide error style Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace HighlightErrorCells
{
    // The example loads or creates a workbook, runs CalculateFormula to materialize error results, then adds a worksheet‑wide ContainsErrors conditional formatting rule that paints error cells yellow with black font, and finally saves the highlighted workbook.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output_highlighted_errors.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a sample workbook.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateSampleWorkbookWithErrors();
                }

                // Calculate formulas to materialize error values.
                workbook.CalculateFormula();

                // Apply conditional formatting to highlight error cells.
                ApplyErrorHighlightConditionalFormatting(workbook);

                // Save the result.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }

        private static Workbook CreateSampleWorkbookWithErrors()
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];
            var cells = ws.Cells;

            // Normal data
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(0);
            cells["A3"].PutValue(5);

            // Formula that causes #DIV/0!
            cells["B1"].Formula = "=A1/A2";

            // Formula that references a non‑existent cell -> #REF!
            cells["B2"].Formula = "=Z100";

            // VLOOKUP that cannot find a match -> #N/A
            cells["B3"].Formula = "=VLOOKUP(999, A1:A3, 1, FALSE)";

            // Text that is not an error (for contrast)
            cells["C1"].PutValue("No error here");

            return wb;
        }

        private static void ApplyErrorHighlightConditionalFormatting(Workbook workbook)
        {
            try
            {
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                if (maxRow < 0 || maxColumn < 0)
                    return; // No data to format.

                var area = new CellArea
                {
                    StartRow = 0,
                    EndRow = maxRow,
                    StartColumn = 0,
                    EndColumn = maxColumn
                };

                int cfIndex = worksheet.ConditionalFormattings.Add();
                var cfCollection = worksheet.ConditionalFormattings[cfIndex];
                cfCollection.AddArea(area);

                // Use the correct enum value ContainsErrors.
                int conditionIndex = cfCollection.AddCondition(FormatConditionType.ContainsErrors);
                var condition = cfCollection[conditionIndex];

                condition.Style.BackgroundColor = Color.Yellow;
                condition.Style.Font.Color = Color.Black;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error applying conditional formatting: " + ex.Message);
            }
        }
    }
}
