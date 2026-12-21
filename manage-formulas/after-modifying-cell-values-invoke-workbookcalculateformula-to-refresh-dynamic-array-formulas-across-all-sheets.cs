// Title: Recalculating dynamic array formulas after cell updates with Workbook.CalculateFormula in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# recalculate SORT dynamic array after modifying cell values | How to refresh spilled range results in an Excel workbook using Aspose.Cells | C# update Excel rows and trigger formula recalculation across all sheets | Invoke Aspose.Cells method to recalc all formulas after adding new data | Refresh dynamic array formulas in .NET after changing worksheet data
// Tags: Workbook.CalculateFormula recalculate dynamic arrays | Aspose.Cells dynamic array formula refresh | C# update Excel cells and recalc formulas | SORT function spilled range handling Aspose.Cells | Save workbook after formula recalculation .NET

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, inserts sample data with a SORT dynamic array formula, modifies existing cells and adds a new row, then calls Workbook.CalculateFormula() to recalculate all formulas—including the dynamic array—across every worksheet, displays the updated spilled range, and saves the workbook.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Path to the workbook. If the file does not exist, a new workbook will be created.
            string inputPath = "DynamicArrayDemo.xlsx";
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a new workbook with sample data and a dynamic array formula
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Data";

                // Header
                ws.Cells["A1"].PutValue("Name");
                ws.Cells["B1"].PutValue("Score");

                // Sample rows
                ws.Cells["A2"].PutValue("Alice");
                ws.Cells["B2"].PutValue(85);
                ws.Cells["A3"].PutValue("Bob");
                ws.Cells["B3"].PutValue(92);
                ws.Cells["A4"].PutValue("Charlie");
                ws.Cells["B4"].PutValue(78);
                ws.Cells["A5"].PutValue("Diana");
                ws.Cells["B5"].PutValue(88);

                // Dynamic array formula: sort by Score descending
                ws.Cells["C1"].Formula = "=SORT(A2:B5,2,-1)";

                Console.WriteLine("Created new workbook with sample data and a dynamic array formula.");
            }

            // -----------------------------------------------------------------
            // Modify cell values to trigger recalculation of dynamic array formulas
            // -----------------------------------------------------------------
            Worksheet dataSheet = workbook.Worksheets["Data"];
            if (dataSheet == null)
            {
                Console.WriteLine("Worksheet \"Data\" not found. Exiting.");
                return;
            }

            // Change an existing score
            dataSheet.Cells["B3"].PutValue(95); // Bob's score increased

            // Add a new row of data
            dataSheet.Cells["A6"].PutValue("Eve");
            dataSheet.Cells["B6"].PutValue(90);

            Console.WriteLine("Modified source data cells.");

            // -----------------------------------------------------------------
            // Recalculate all formulas across all worksheets, including dynamic arrays
            // -----------------------------------------------------------------
            workbook.CalculateFormula();
            Console.WriteLine("Workbook.CalculateFormula() invoked to refresh all formulas.");

            // -----------------------------------------------------------------
            // Display the results of the dynamic array formula (spilled range)
            // -----------------------------------------------------------------
            Console.WriteLine("\nDynamic array formula results after recalculation:");
            int maxRow = dataSheet.Cells.MaxDataRow;
            for (int row = 0; row <= maxRow; row++)
            {
                Cell cellC = dataSheet.Cells[row, 2]; // Column C (index 2)
                // Skip cells that are null (empty)
                if (cellC.Type != CellValueType.IsNull)
                {
                    string name = cellC.StringValue;
                    string score = dataSheet.Cells[row, 3].StringValue; // Column D (index 3)
                    Console.WriteLine($"Row {row + 1}: Name = {name}, Score = {score}");
                }
            }

            // -----------------------------------------------------------------
            // Save the updated workbook
            // -----------------------------------------------------------------
            string outputPath = "DynamicArrayDemo_Output.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
