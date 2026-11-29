// Title: Extract numeric and date cells from an Excel workbook for statistical analysis using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells read only numeric and date cells from an existing XLSX workbook | How to iterate through worksheet cells and collect numbers and dates with Aspose.Cells .NET | Perform statistical calculations on numeric and datetime cells after loading a workbook in Aspose.Cells | Aspose.Cells filter cells by CellValueType IsNumeric and IsDateTime in C# | Save analysis results to a new worksheet using Aspose.Cells after extracting numeric/date data
// Tags: numeric cell extraction Aspose.Cells .NET | datetime cell extraction Aspose.Cells C# | cell type filtering Aspose.Cells | statistical summary worksheet Aspose.Cells | load workbook iterate cells Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FilterDataKindDemo
{
    // Loads a template XLSX workbook, iterates through all cells to collect numeric and DateTime values, computes sum, average, min, max for numbers and earliest/latest dates, writes these statistics to a new worksheet, and saves the result as AnalyzedResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the template workbook (replace with your actual file)
            string templatePath = "template.xlsx";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file \"{templatePath}\" not found.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Configure LoadOptions (numeric and date cells will be filtered
                //    manually after loading because LoadDataFilter is not available
                //    in the current Aspose.Cells version).
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);

                // -----------------------------------------------------------------
                // 2. Load the workbook with the configured options.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(templatePath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0]; // Assuming analysis on the first sheet

                // -----------------------------------------------------------------
                // 3. Gather numeric and date values for statistical analysis.
                // -----------------------------------------------------------------
                List<double> numericValues = new List<double>();
                List<DateTime> dateValues = new List<DateTime>();

                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null) continue;

                        // Numeric cells (including dates stored as numbers)
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            numericValues.Add(cell.DoubleValue);
                        }
                        // Explicit DateTime cells
                        else if (cell.Type == CellValueType.IsDateTime)
                        {
                            dateValues.Add(cell.DateTimeValue);
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 4. Perform statistical calculations.
                // -----------------------------------------------------------------
                double sum = 0, avg = 0, min = 0, max = 0;
                DateTime earliest = DateTime.MaxValue, latest = DateTime.MinValue;

                Console.WriteLine("=== Statistical Analysis (Numeric & Date Cells) ===");

                if (numericValues.Count > 0)
                {
                    foreach (double v in numericValues) sum += v;
                    avg = sum / numericValues.Count;

                    min = double.MaxValue;
                    max = double.MinValue;
                    foreach (double v in numericValues)
                    {
                        if (v < min) min = v;
                        if (v > max) max = v;
                    }

                    Console.WriteLine($"Numeric Cells Count : {numericValues.Count}");
                    Console.WriteLine($"Sum                : {sum}");
                    Console.WriteLine($"Average            : {avg}");
                    Console.WriteLine($"Minimum            : {min}");
                    Console.WriteLine($"Maximum            : {max}");
                }
                else
                {
                    Console.WriteLine("No numeric cells found.");
                }

                if (dateValues.Count > 0)
                {
                    foreach (DateTime dt in dateValues)
                    {
                        if (dt < earliest) earliest = dt;
                        if (dt > latest) latest = dt;
                    }

                    Console.WriteLine($"Date Cells Count   : {dateValues.Count}");
                    Console.WriteLine($"Earliest Date      : {earliest:d}");
                    Console.WriteLine($"Latest Date        : {latest:d}");
                }
                else
                {
                    Console.WriteLine("No date cells found.");
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Write the results back to a new worksheet.
                // -----------------------------------------------------------------
                Worksheet resultSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                resultSheet.Name = "Statistics";

                int r = 0;
                resultSheet.Cells[r, 0].PutValue("Metric");
                resultSheet.Cells[r, 1].PutValue("Value");
                r++;

                if (numericValues.Count > 0)
                {
                    resultSheet.Cells[r++, 0].PutValue("Numeric Count");
                    resultSheet.Cells[r - 1, 1].PutValue(numericValues.Count);
                    resultSheet.Cells[r++, 0].PutValue("Numeric Sum");
                    resultSheet.Cells[r - 1, 1].PutValue(sum);
                    resultSheet.Cells[r++, 0].PutValue("Numeric Average");
                    resultSheet.Cells[r - 1, 1].PutValue(avg);
                    resultSheet.Cells[r++, 0].PutValue("Numeric Min");
                    resultSheet.Cells[r - 1, 1].PutValue(min);
                    resultSheet.Cells[r++, 0].PutValue("Numeric Max");
                    resultSheet.Cells[r - 1, 1].PutValue(max);
                }

                if (dateValues.Count > 0)
                {
                    resultSheet.Cells[r++, 0].PutValue("Date Count");
                    resultSheet.Cells[r - 1, 1].PutValue(dateValues.Count);
                    resultSheet.Cells[r++, 0].PutValue("Earliest Date");
                    resultSheet.Cells[r - 1, 1].PutValue(earliest);
                    resultSheet.Cells[r++, 0].PutValue("Latest Date");
                    resultSheet.Cells[r - 1, 1].PutValue(latest);
                }

                // Save the workbook with the statistics sheet.
                string outputPath = "AnalyzedResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Analysis complete. Results saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
