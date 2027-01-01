// Title: C# routine to add Chinese‑language subtotal rows to every worksheet in an Excel workbook using Aspose.Cells
// Common Searches: how to generate subtotal rows with Chinese total labels in an Excel workbook using Aspose.Cells C# | Aspose.Cells C# add subtotals to each worksheet with custom globalization settings | C# code to apply the Subtotal method across all sheets and localize sum and average labels | using SettableGlobalizationSettings to change total and grand total names in Aspose.Cells | batch process Excel files to insert subtotals with localized grand total names in .NET
// Tags: Aspose.Cells subtotal with custom globalization | C# localized total labels in Excel | apply Subtotal method to multiple worksheets | SettableGlobalizationSettings Chinese total names | Excel workbook batch subtotal automation

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace SubtotalWithLocalization
{
    // Custom globalization settings to provide localized names for totals.
    // The example loads an input workbook, assigns a custom SettableGlobalizationSettings that returns Chinese names for total and grand‑total labels, iterates through each worksheet to identify numeric columns, uses the Cells.Subtotal method grouped by the first column to insert sum rows with localized labels, and saves the updated workbook.
    public class MyGlobalizationSettings : SettableGlobalizationSettings
    {
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            return functionType switch
            {
                ConsolidationFunction.Sum => "合计",          // "Total"
                ConsolidationFunction.Average => "平均值",   // "Average"
                ConsolidationFunction.Count => "计数",      // "Count"
                ConsolidationFunction.Max => "最大值",      // "Maximum"
                ConsolidationFunction.Min => "最小值",      // "Minimum"
                _ => base.GetTotalName(functionType)
            };
        }

        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            return functionType switch
            {
                ConsolidationFunction.Sum => "总计",          // "Grand Total"
                ConsolidationFunction.Average => "总体平均", // "Grand Average"
                ConsolidationFunction.Count => "总体计数",
                ConsolidationFunction.Max => "总体最大值",
                ConsolidationFunction.Min => "总体最小值",
                _ => base.GetGrandTotalName(functionType)
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SubtotalWithLocalization <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Apply custom globalization settings for localized total labels.
                workbook.Settings.GlobalizationSettings = new MyGlobalizationSettings();

                // Process each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        Cells cells = sheet.Cells;
                        int maxRow = cells.MaxDataRow;
                        int maxCol = cells.MaxDataColumn;

                        if (maxRow < 0 || maxCol < 0)
                        {
                            // Empty sheet – skip.
                            continue;
                        }

                        // Determine numeric columns (excluding the first column which is used for grouping).
                        int[] numericColumns = GetNumericColumnIndexes(cells, maxRow, maxCol, startColumn: 1);
                        if (numericColumns.Length == 0)
                        {
                            // No numeric data to subtotal.
                            continue;
                        }

                        // Define the area that contains the data (including header row).
                        CellArea area = CellArea.CreateCellArea(0, 0, maxRow, maxCol);

                        // Apply subtotals:
                        //   groupBy = 0 (first column)
                        //   replace = true (replace existing subtotals if any)
                        //   pageBreaks = false (no page breaks)
                        //   summaryBelowData = true (place summary rows below each group)
                        cells.Subtotal(area, 0, ConsolidationFunction.Sum, numericColumns, true, false, true);
                    }
                    catch (Exception sheetEx)
                    {
                        Console.WriteLine($"Error processing sheet \"{sheet.Name}\": {sheetEx.Message}");
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with subtotals to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Returns the zero‑based indexes of columns that contain at least one numeric cell.
        private static int[] GetNumericColumnIndexes(Cells cells, int maxRow, int maxCol, int startColumn)
        {
            var list = new List<int>();
            for (int col = startColumn; col <= maxCol; col++)
            {
                for (int row = 0; row <= maxRow; row++)
                {
                    if (cells[row, col].Type == CellValueType.IsNumeric)
                    {
                        list.Add(col);
                        break;
                    }
                }
            }
            return list.ToArray();
        }
    }
}
