using System;
using System.Drawing;
using Aspose.Cells;

namespace DuplicateConditionalFormattingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data in column B (B1 = header, B2:B10 values)
                // -----------------------------------------------------------------
                worksheet.Cells["B1"].PutValue("ProductCode");
                string[] sampleValues = { "A100", "B200", "C300", "A100", "D400", "B200", "E500", "F600", "C300" };
                for (int i = 0; i < sampleValues.Length; i++)
                {
                    // Rows are 0‑based, so B2 is row index 1
                    worksheet.Cells[i + 1, 1].PutValue(sampleValues[i]);
                }

                // -----------------------------------------------------------------
                // 3. Define the range that will be checked for duplicates (B2:B10)
                // -----------------------------------------------------------------
                string duplicateRange = "B2:B10";

                // -----------------------------------------------------------------
                // 4. Add a ConditionalFormatting rule to the range
                // -----------------------------------------------------------------
                int cfIndex = worksheet.ConditionalFormattings.Add();
                FormatConditionCollection cf = worksheet.ConditionalFormattings[cfIndex];

                // Set the target range for this conditional formatting
                CellArea area = new CellArea
                {
                    StartRow = 1,   // B2 -> row 1 (0‑based)
                    StartColumn = 1, // column B -> index 1
                    EndRow = 9,     // B10 -> row 9
                    EndColumn = 1
                };
                cf.AddArea(area);

                // -----------------------------------------------------------------
                // 5. Add a condition of type DuplicateValues.
                //    For DuplicateValues the formula parameters are not required.
                // -----------------------------------------------------------------
                int conditionIndex = cf.AddCondition(FormatConditionType.DuplicateValues);

                // -----------------------------------------------------------------
                // 6. Create a style that will be applied to duplicate cells.
                // -----------------------------------------------------------------
                Style duplicateStyle = workbook.CreateStyle();
                duplicateStyle.ForegroundColor = Color.LightYellow;
                duplicateStyle.Pattern = BackgroundType.Solid;

                // Assign the style to the condition we just created.
                cf[conditionIndex].Style = duplicateStyle;

                // -----------------------------------------------------------------
                // 7. Save the workbook to a file.
                // -----------------------------------------------------------------
                string outputPath = "DuplicateConditionalFormatting.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Duplicate values in column B are highlighted with a light yellow background.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here – do not hide failures.
                Console.WriteLine("An error occurred while applying conditional formatting:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}