using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Populate cells B2 through B10 with sample data
        // B2 is row index 1, column index 1 (zero‑based)
        for (int row = 1; row <= 9; row++) // rows 1..9 correspond to B2..B10
        {
            cells[row, 1].PutValue($"Sample{row}");
        }

        // Add a new scenario named "Baseline"
        ScenarioCollection scenarioCollection = worksheet.Scenarios;
        int baselineIndex = scenarioCollection.Add("Baseline");
        Scenario baselineScenario = scenarioCollection[baselineIndex];

        // Capture the current values of B2:B10 into the scenario's input cells
        for (int row = 1; row <= 9; row++)
        {
            Cell cell = cells[row, 1];
            // Retrieve the cell's current value as a string (handles numbers, text, dates, etc.)
            string currentValue = cell.StringValue;

            // Add the input cell to the scenario (row, column, value)
            baselineScenario.InputCells.Add(row, 1, currentValue);
        }

        // Optionally make the new scenario the active one
        scenarioCollection.ActiveIndex = baselineIndex;

        // Save the workbook to disk
        string outputPath = Path.Combine(Environment.CurrentDirectory, "BaselineScenario.xlsx");
        workbook.Save(outputPath);

        Console.WriteLine($"Workbook with Baseline scenario saved to: {outputPath}");
    }
}