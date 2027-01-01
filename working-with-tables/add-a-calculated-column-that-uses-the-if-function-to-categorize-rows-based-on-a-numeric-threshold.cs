// Title: Add a calculated column with an IF formula to categorize rows by a numeric threshold using Aspose.Cells for .NET (C#)
// Common Searches: how to insert an IF formula into a new column with Aspose.Cells C# | categorize Excel rows as High or Low based on a threshold using Aspose.Cells | programmatically add a calculated column to an existing workbook with Aspose.Cells .NET | apply conditional logic to each row in an Excel sheet using Aspose.Cells API | recalculate formulas after adding a new column in Aspose.Cells
// Tags: create IF calculated column Aspose.Cells | row categorization by numeric threshold C# | assign conditional formula to cells Aspose.Cells | recalculate all formulas Aspose.Cells .NET | dynamic column addition Excel Aspose

using System;
using Aspose.Cells;

// The sample loads an existing workbook (or creates one with sample data), adds a new "Category" column, and writes an IF formula for each data row that compares the numeric value in column B to a specified threshold, labeling the row as "High" or "Low". After assigning the formulas, it recalculates the workbook and saves the result.
class Program
{
    static void Main()
    {
        // Input and output file paths
        string inputPath = "InputData.xlsx";
        string outputPath = "OutputData.xlsx";

        // Numeric threshold for categorization
        double threshold = 100.0;

        // Load the workbook; if the file does not exist, create a sample workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook from '{inputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unable to load '{inputPath}': {ex.Message}");
            Console.WriteLine("Creating a new workbook with sample data.");

            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // Header row
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Value");

            // Sample data rows
            ws.Cells["A2"].PutValue("Item1");
            ws.Cells["B2"].PutValue(80);
            ws.Cells["A3"].PutValue("Item2");
            ws.Cells["B3"].PutValue(150);
            ws.Cells["A4"].PutValue("Item3");
            ws.Cells["B4"].PutValue(120);
        }

        // Work with the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Determine the last row that contains data (zero‑based index)
        int maxDataRow = worksheet.Cells.MaxDataRow;

        // Column indexes (zero‑based)
        int valueColumnIndex = 1;      // Column B – numeric values
        int categoryColumnIndex = 2;   // Column C – new calculated column

        // Write header for the new calculated column
        worksheet.Cells[0, categoryColumnIndex].PutValue("Category");

        // Apply the IF formula to each data row
        for (int row = 1; row <= maxDataRow; row++)
        {
            // Build a cell reference for the value column, e.g., B2, B3, …
            string valueCellRef = CellsHelper.CellIndexToName(valueColumnIndex, row);

            // Construct the IF formula: =IF(B2>100,"High","Low")
            string formula = $"IF({valueCellRef}>{threshold},\"High\",\"Low\")";

            // Assign the formula to the new column cell
            worksheet.Cells[row, categoryColumnIndex].Formula = formula;
        }

        // Recalculate all formulas so that the new column contains actual values
        workbook.CalculateFormula();

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
