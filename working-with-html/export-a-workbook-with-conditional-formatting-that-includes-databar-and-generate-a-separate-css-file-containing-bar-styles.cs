// Title: Export a workbook with DataBar conditional formatting to HTML and generate an external CSS file using Aspose.Cells in C#
// Common Searches: Aspose.Cells export worksheet with DataBar conditional formatting to HTML C# | Create external CSS file for DataBar style when saving Excel as HTML using Aspose.Cells | C# code to save Excel workbook as HTML with separate CSS for conditional formatting bars | Generate CSS for DataBar conditional formatting in Aspose.Cells HTML output | Save workbook as HTML without embedded CSS using Aspose.Cells C#
// Tags: Aspose.Cells HTML export DataBar formatting | External CSS generation for Excel DataBar | C# save workbook as HTML separate CSS Aspose.Cells | Conditional formatting DataBar to CSS Aspose.Cells | DataBar style definition in external CSS C#

using System;
using System.IO;
using Aspose.Cells;

namespace DataBarConditionalFormattingExport
{
    // The example creates a workbook, fills it with employee names and scores, applies a DataBar conditional formatting rule to the score column, saves the worksheet as an HTML file with Aspose.Cells, writes a simple external CSS file that defines the DataBar appearance, displays the generated CSS, and finally saves the original workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookFile = "DataBarWorkbook.xlsx";
            const string htmlFile = "DataBarWorkbook.html";
            const string cssFile = "DataBarStyles.css";

            try
            {
                // 1. Create a workbook and populate sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Employee");
                cells["B1"].PutValue("Score");

                string[] employees = { "Alice", "Bob", "Charlie", "Diana", "Ethan" };
                double[] scores = { 78, 92, 55, 68, 84 };

                for (int i = 0; i < employees.Length; i++)
                {
                    cells[i + 2, 0].PutValue(employees[i]);   // Column A
                    cells[i + 2, 1].PutValue(scores[i]);     // Column B
                }

                // 2. Add Conditional Formatting with a DataBar
                int firstRow = 1;                     // Row 2 (zero‑based)
                int lastRow = employees.Length;       // Last data row index
                int firstColumn = 1;                  // Column B (zero‑based)
                int lastColumn = 1;

                int cfIndex = sheet.ConditionalFormattings.Add();
                var cf = sheet.ConditionalFormattings[cfIndex];

                var area = new CellArea
                {
                    StartRow = firstRow,
                    EndRow = lastRow,
                    StartColumn = firstColumn,
                    EndColumn = lastColumn
                };
                cf.AddArea(area);

                int conditionIndex = cf.AddCondition(FormatConditionType.DataBar, OperatorType.None, null, null);
                var condition = cf[conditionIndex];

                // Configure the DataBar
                var dataBar = condition.DataBar;
                dataBar.MinLength = 0;
                dataBar.MaxLength = 100;
                dataBar.ShowValue = true;
                // AxisPosition defaults to None; no need to set explicitly

                // 3. Save the workbook as HTML (embedded CSS)
                var htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportImagesAsBase64 = false
                };

                workbook.Save(htmlFile, htmlOptions);
                Console.WriteLine($"Workbook saved as HTML: {htmlFile}");

                // 4. Generate a simple external CSS file for the DataBar style
                try
                {
                    string cssContent = @"
.databar {
    background-color: LightGreen;
    border: 1px solid DarkGreen;
}
";
                    File.WriteAllText(cssFile, cssContent);
                    Console.WriteLine($"External CSS generated: {cssFile}");
                }
                catch (Exception cssEx)
                {
                    Console.WriteLine("Failed to write CSS file:");
                    Console.WriteLine(cssEx.Message);
                }

                // 5. Display the generated CSS content
                if (File.Exists(cssFile))
                {
                    Console.WriteLine("\n--- Generated CSS Content ---\n");
                    Console.WriteLine(File.ReadAllText(cssFile));
                }
                else
                {
                    Console.WriteLine("Warning: CSS file was not created.");
                }

                // 6. Save the original workbook in XLSX format
                workbook.Save(workbookFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nOriginal workbook saved as: {workbookFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
