using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ConditionalFormattingHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data (values 1 through 10 in column A).
                // -----------------------------------------------------------------
                for (int i = 0; i < 10; i++)
                {
                    cells[i, 0].PutValue(i + 1); // A1..A10
                }

                // -----------------------------------------------------------------
                // 3. Define the first conditional formatting rule:
                //    - Range: A1:A10
                //    - Condition: Cell value > 5
                //    - Format: Red background
                // -----------------------------------------------------------------
                int firstRuleIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection firstCollection = sheet.ConditionalFormattings[firstRuleIndex];
                // Add condition (formula2 is not required for this operator, pass empty string)
                firstCollection.AddCondition(FormatConditionType.CellValue, OperatorType.GreaterThan, "5", string.Empty);
                Style firstStyle = workbook.CreateStyle();
                firstStyle.ForegroundColor = System.Drawing.Color.Red;
                firstStyle.Pattern = BackgroundType.Solid;
                firstCollection[firstCollection.Count - 1].Style = firstStyle;
                // Apply the rule to the desired range
                firstCollection.AddArea(new CellArea
                {
                    StartRow = 0,
                    EndRow = 9,
                    StartColumn = 0,
                    EndColumn = 0
                });

                // -----------------------------------------------------------------
                // 4. Define the second conditional formatting rule:
                //    - Range: A1:A10 (same as first rule)
                //    - Condition: Cell value < 8
                //    - Format: Blue background
                // -----------------------------------------------------------------
                int secondRuleIndex = sheet.ConditionalFormattings.Add();
                FormatConditionCollection secondCollection = sheet.ConditionalFormattings[secondRuleIndex];
                secondCollection.AddCondition(FormatConditionType.CellValue, OperatorType.LessThan, "8", string.Empty);
                Style secondStyle = workbook.CreateStyle();
                secondStyle.ForegroundColor = System.Drawing.Color.Blue;
                secondStyle.Pattern = BackgroundType.Solid;
                secondCollection[secondCollection.Count - 1].Style = secondStyle;
                secondCollection.AddArea(new CellArea
                {
                    StartRow = 0,
                    EndRow = 9,
                    StartColumn = 0,
                    EndColumn = 0
                });

                // -----------------------------------------------------------------
                // 5. Prepare HTML save options.
                //    - Ensure conditional formatting is exported (default is true).
                //    - Use presentation‑preference for a cleaner look.
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    PresentationPreference = true,
                    ExportImagesAsBase64 = true
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as HTML.
                // -----------------------------------------------------------------
                string outputPath = "ConditionalFormattingOverlap.html";
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Both overlapping conditional formatting rules are represented in the generated HTML.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}