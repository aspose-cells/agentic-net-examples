// Title: Export an Excel workbook to HTML without conditional formatting and verify the style is omitted using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML without conditional formatting | how to remove conditional formatting before saving Excel as HTML in .NET | check if conditional formatting colors are excluded from generated HTML with Aspose.Cells | C# code to clear ConditionalFormattings and save HTML using Aspose.Cells | validate that red background style is not present in HTML output from Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportConditionalFormatting false alternative method
// Tags: disable conditional formatting during HTML export Aspose.Cells | remove ConditionalFormattings from workbook before saving as HTML C# | detect absence of red background style in generated HTML | copy workbook and clear conditional formatting Aspose.Cells | Aspose.Cells HTML export without conditional formatting example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

// The sample creates a workbook, adds a conditional formatting rule that colors cells red when the value exceeds 15, then saves two HTML files: one after clearing all ConditionalFormattings to ensure no red‑background style appears, and another with the default settings to confirm the style is exported. It reads each HTML file and checks for the red color code, reporting success when the style is omitted and failure when it is present.
class Program
{
    static void Main()
    {
        try
        {
            // Paths for the output HTML files
            string htmlPath = "ConditionalFormattingDemo.html";
            string htmlPathWithCf = "ConditionalFormattingDemo_WithCF.html";

            // ------------------------------------------------------------
            // 1. Create a workbook and add sample data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some data
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["A3"].PutValue(30);

            // ------------------------------------------------------------
            // 2. Add a conditional formatting rule:
            //    If cell value > 15, set background color to Red
            // ------------------------------------------------------------
            int cfIndex = sheet.ConditionalFormattings.Add();
            var cfCollection = sheet.ConditionalFormattings[cfIndex];

            // Define the range A1:A3
            var area = new CellArea
            {
                StartRow = 0,
                StartColumn = 0,
                EndRow = 2,
                EndColumn = 0
            };
            cfCollection.AddArea(area);

            // Add the condition (CellValue > 15)
            int conditionIdx = cfCollection.AddCondition(
                FormatConditionType.CellValue,
                OperatorType.GreaterThan,
                "15",
                null);

            // Set the style for the condition (red background)
            var condition = cfCollection[conditionIdx];
            condition.Style.BackgroundColor = System.Drawing.Color.Red;

            // ------------------------------------------------------------
            // 3. Save HTML without conditional formatting
            //    (by removing conditional formatting before saving)
            // ------------------------------------------------------------
            Workbook wbWithoutCf = new Workbook();
            wbWithoutCf.Copy(workbook); // copy source workbook into a new instance

            // Remove conditional formatting from the copy
            Worksheet sheetCopy = wbWithoutCf.Worksheets[0];
            sheetCopy.ConditionalFormattings.Clear();

            var htmlOptions = new HtmlSaveOptions
            {
                ExportImagesAsBase64 = true,
                ExportActiveWorksheetOnly = true
                // ExportConditionalFormatting is not available in this version;
                // conditional formatting has been removed above.
            };

            wbWithoutCf.Save(htmlPath, htmlOptions);
            Console.WriteLine($"Workbook saved to HTML (no CF) at: {Path.GetFullPath(htmlPath)}");

            // ------------------------------------------------------------
            // 4. Verify that conditional formatting styles are NOT present
            // ------------------------------------------------------------
            if (File.Exists(htmlPath))
            {
                try
                {
                    string htmlContent = File.ReadAllText(htmlPath);
                    bool containsRedBackground = htmlContent.IndexOf("#FF0000", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                                 htmlContent.IndexOf("background-color:red", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                                 htmlContent.IndexOf("background-color:#ff0000", StringComparison.OrdinalIgnoreCase) >= 0;

                    Console.WriteLine(containsRedBackground
                        ? "FAILURE: Conditional formatting style was found in the HTML output."
                        : "SUCCESS: Conditional formatting style is NOT present in the HTML output.");
                }
                catch (Exception readEx)
                {
                    Console.WriteLine($"Error reading HTML file without CF: {readEx.Message}");
                }
            }
            else
            {
                Console.WriteLine("ERROR: HTML file without conditional formatting was not created.");
            }

            // ------------------------------------------------------------
            // 5. Save HTML with conditional formatting (default behavior)
            // ------------------------------------------------------------
            var htmlOptionsWithCf = new HtmlSaveOptions
            {
                ExportImagesAsBase64 = true,
                ExportActiveWorksheetOnly = true
                // ExportConditionalFormatting defaults to true
            };

            workbook.Save(htmlPathWithCf, htmlOptionsWithCf);
            Console.WriteLine($"Workbook saved to HTML (with CF) at: {Path.GetFullPath(htmlPathWithCf)}");

            // ------------------------------------------------------------
            // 6. Verify that conditional formatting styles ARE present
            // ------------------------------------------------------------
            if (File.Exists(htmlPathWithCf))
            {
                try
                {
                    string htmlWithCf = File.ReadAllText(htmlPathWithCf);
                    bool containsRedInCf = htmlWithCf.IndexOf("#FF0000", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                           htmlWithCf.IndexOf("background-color:red", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                           htmlWithCf.IndexOf("background-color:#ff0000", StringComparison.OrdinalIgnoreCase) >= 0;

                    Console.WriteLine(containsRedInCf
                        ? "When conditional formatting is exported, red background is present (as expected)."
                        : "When conditional formatting is exported, red background is NOT found (unexpected).");
                }
                catch (Exception readEx)
                {
                    Console.WriteLine($"Error reading HTML file with CF: {readEx.Message}");
                }
            }
            else
            {
                Console.WriteLine("ERROR: HTML file with conditional formatting was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
