using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace FormulaSummaryExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: FormulaSummaryExport <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Dictionary to hold per‑worksheet function counts
            // Key: worksheet name, Value: another dictionary (function name -> count)
            var summaryData = new Dictionary<string, Dictionary<string, int>>(StringComparer.OrdinalIgnoreCase);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                var functionCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                Cells cells = sheet.Cells;

                // Determine the used range to limit iteration
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null || !cell.IsFormula)
                            continue;

                        string formula = cell.Formula; // e.g. "=SUM(A1:B5)"
                        if (string.IsNullOrEmpty(formula) || !formula.StartsWith("="))
                            continue;

                        // Extract the function name (text between '=' and first '(' )
                        int openParenIndex = formula.IndexOf('(');
                        if (openParenIndex <= 1) // No '(' or malformed formula
                            continue;

                        string funcName = formula.Substring(1, openParenIndex - 1).Trim().ToUpperInvariant();

                        // Count the function
                        if (functionCounts.ContainsKey(funcName))
                            functionCounts[funcName]++;
                        else
                            functionCounts[funcName] = 1;
                    }
                }

                summaryData[sheet.Name] = functionCounts;
            }

            // Add (or replace) the summary worksheet
            const string summarySheetName = "FormulaSummary";
            Worksheet summarySheet = workbook.Worksheets[summarySheetName];
            if (summarySheet != null)
                workbook.Worksheets.RemoveAt(summarySheet.Index);
            summarySheet = workbook.Worksheets.Add(summarySheetName);

            // Write headers
            Cells summaryCells = summarySheet.Cells;
            summaryCells[0, 0].PutValue("Worksheet");
            summaryCells[0, 1].PutValue("Function");
            summaryCells[0, 2].PutValue("Count");

            int currentRow = 1;

            foreach (var sheetEntry in summaryData)
            {
                string sheetName = sheetEntry.Key;
                var funcDict = sheetEntry.Value;

                if (funcDict.Count == 0)
                {
                    // No formulas in this sheet – still record the sheet with a placeholder
                    summaryCells[currentRow, 0].PutValue(sheetName);
                    summaryCells[currentRow, 1].PutValue("(No formulas)");
                    summaryCells[currentRow, 2].PutValue(0);
                    currentRow++;
                    continue;
                }

                foreach (var funcEntry in funcDict)
                {
                    summaryCells[currentRow, 0].PutValue(sheetName);
                    summaryCells[currentRow, 1].PutValue(funcEntry.Key);
                    summaryCells[currentRow, 2].PutValue(funcEntry.Value);
                    currentRow++;
                }
            }

            // Auto‑fit columns for better readability
            summarySheet.AutoFitColumn(0);
            summarySheet.AutoFitColumn(1);
            summarySheet.AutoFitColumn(2);

            // Save the workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Summary worksheet created and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
            }
        }
    }
}