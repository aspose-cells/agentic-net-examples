using System;
using System.Collections.Generic;
using Aspose.Cells;

class MaxIfsComparison
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Populate sample data
        // Column A: Values, Column B: Criteria
        double[] values = { 10, 20, 30, 40, 50, 60, 70, 80, 90 };
        string[] criteria = { "X", "Y", "X", "Y", "X", "Y", "X", "Y", "X" };

        for (int i = 0; i < values.Length; i++)
        {
            cells[i + 1, 0].PutValue(values[i]);      // A2:A10
            cells[i + 1, 1].PutValue(criteria[i]);   // B2:B10
        }

        // Insert MAXIFS formula in cell C2
        // =MAXIFS(A2:A10, B2:B10, "X")
        cells["C2"].Formula = "=MAXIFS(A2:A10, B2:B10, \"X\")";

        // Calculate using Aspose.Cells default calculation engine
        workbook.CalculateFormula();

        // Retrieve the result from the default engine
        double defaultResult = cells["C2"].DoubleValue;

        // Compute MAXIFS using a custom engine with advanced caching
        double customResult = CustomMaxIfs(
            GetColumnValues(cells, 0, 2, values.Length + 1),   // Values from A2:A10
            GetColumnValues(cells, 1, 2, values.Length + 1),   // Criteria from B2:B10
            "X"
        );

        // Output comparison
        Console.WriteLine($"Default MAXIFS result: {defaultResult}");
        Console.WriteLine($"Custom MAXIFS result : {customResult}");
        Console.WriteLine($"Results match: {Math.Abs(defaultResult - customResult) < 1e-9}");
    }

    // Helper to extract a range of numeric/string values from a column
    private static List<object> GetColumnValues(Cells cells, int columnIndex, int startRow, int endRow)
    {
        List<object> list = new List<object>();
        for (int row = startRow; row <= endRow; row++)
        {
            Cell cell = cells[row, columnIndex];
            if (cell.Type == CellValueType.IsNumeric)
                list.Add(cell.DoubleValue);
            else
                list.Add(cell.StringValue);
        }
        return list;
    }

    // Custom MAXIFS implementation with caching of criteria matches
    private static double CustomMaxIfs(List<object> values, List<object> criteriaRange, string criteria)
    {
        // Cache for criteria evaluation results to avoid repeated string comparisons
        Dictionary<int, bool> criteriaCache = new Dictionary<int, bool>();

        double max = double.MinValue;
        bool found = false;

        for (int i = 0; i < values.Count; i++)
        {
            // Evaluate criteria once per row and cache the result
            if (!criteriaCache.ContainsKey(i))
            {
                bool match = criteriaRange[i]?.ToString() == criteria;
                criteriaCache[i] = match;
            }

            if (criteriaCache[i])
            {
                double val = Convert.ToDouble(values[i]);
                if (!found || val > max)
                {
                    max = val;
                    found = true;
                }
            }
        }

        // If no match is found, MAXIFS returns 0 according to Excel behavior
        return found ? max : 0;
    }
}