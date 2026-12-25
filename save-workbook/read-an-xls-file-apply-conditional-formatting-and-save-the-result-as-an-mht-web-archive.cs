using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.LowCode;

namespace AsposeCellsMhtExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input XLS file path and output MHT file path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AsposeCellsMhtExport <input.xls> <output.mht>");
                return;
            }

            string inputXlsPath = args[0];
            string outputMhtPath = args[1];

            if (!File.Exists(inputXlsPath))
            {
                Console.WriteLine($"Error: Input file \"{inputXlsPath}\" does not exist.");
                return;
            }

            // Temporary file to hold the workbook after applying conditional formatting
            string tempXlsPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xls");

            try
            {
                // Load the workbook from the provided XLS file
                Workbook workbook = new Workbook(inputXlsPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Apply a simple conditional formatting rule:
                // Highlight cells in the range A1:A10 that are greater than 50
                // with a solid yellow background.
                // ------------------------------------------------------------
                // 1. Add a new ConditionalFormatting object to the worksheet
                int cfIndex = worksheet.ConditionalFormattings.Add();
                var conditionalFormatting = worksheet.ConditionalFormattings[cfIndex];

                // 2. Define the area the rule applies to (A1:A10)
                // CellArea uses zero‑based indexes
                var area = new CellArea
                {
                    StartRow = 0,
                    StartColumn = 0,
                    EndRow = 9,
                    EndColumn = 0
                };
                conditionalFormatting.AddArea(area);

                // 3. Add a condition: Cell value > 50
                int conditionIndex = conditionalFormatting.AddCondition(
                    FormatConditionType.CellValue,
                    OperatorType.GreaterThan,
                    "50",
                    string.Empty);

                // 4. Configure the style for the condition
                Style style = conditionalFormatting[conditionIndex].Style;
                style.ForegroundColor = Color.Yellow;
                style.Pattern = BackgroundType.Solid;
                conditionalFormatting[conditionIndex].Style = style;

                // Save the modified workbook to a temporary XLS file
                workbook.Save(tempXlsPath, SaveFormat.Excel97To2003);
                Console.WriteLine($"Workbook with conditional formatting saved to temporary file: {tempXlsPath}");

                // ------------------------------------------------------------
                // Convert the temporary XLS file to MHT using HtmlConverter
                // ------------------------------------------------------------
                HtmlConverter.Process(tempXlsPath, outputMhtPath);
                Console.WriteLine($"Conversion successful. MHT file created at: {outputMhtPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary file if it exists
                if (File.Exists(tempXlsPath))
                {
                    try
                    {
                        File.Delete(tempXlsPath);
                    }
                    catch
                    {
                        // If deletion fails, ignore – the OS will clean up temp files eventually.
                    }
                }
            }
        }
    }
}