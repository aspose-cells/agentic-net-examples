// Title: How to retrieve a specific cell value from a ReferredArea using GetValue(rowOffset, colOffset) in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get value from ReferredArea using row and column offsets | how to read a precedent cell value with ReferredArea.GetValue in Aspose.Cells | handling out of range offsets when calling ReferredArea.GetValue in C# | example of using GetPrecedents and GetValue to retrieve a single cell in Aspose.Cells | Aspose.Cells formula precedents retrieve specific cell by offset
// Tags: ReferredArea.GetValue offset access | Aspose.Cells access precedent cell | C# extract single cell from referenced range | error handling for ReferredArea.GetValue | calculate formulas before reading precedents Aspose.Cells

using System;
using Aspose.Cells;

namespace ReferredAreaGetValueDemo
{
    // The example creates a workbook, fills a 2x2 range, adds a SUM formula, calculates formulas, obtains the formula cell's precedents as a ReferredArea, and demonstrates using ReferredArea.GetValue(rowOffset, colOffset) to fetch a specific cell value (e.g., B1). It also shows how to detect error strings returned by GetValue and how to handle out‑of‑range offsets safely.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate a simple 2x2 range with numeric values
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["A2"].PutValue(20);
            sheet.Cells["B1"].PutValue(30);
            sheet.Cells["B2"].PutValue(40);

            // Create a formula cell that references the range A1:B2
            Cell formulaCell = sheet.Cells["C1"];
            formulaCell.Formula = "=SUM(A1:B2)";

            // Calculate formulas so that any dependent values are up‑to‑date
            workbook.CalculateFormula();

            // Retrieve the referred areas (precedents) of the formula cell
            ReferredAreaCollection precedents = formulaCell.GetPrecedents();

            if (precedents == null || precedents.Count == 0)
            {
                Console.WriteLine("No precedents found for the formula cell.");
                return;
            }

            // Use the first referred area (there is only one in this example)
            ReferredArea area = precedents[0];

            // Display basic information about the referred area
            Console.WriteLine($"Referred Area Details:");
            Console.WriteLine($"- Sheet Name : {area.SheetName}");
            Console.WriteLine($"- Start Cell : {CellsHelper.CellIndexToName(area.StartRow, area.StartColumn)}");
            Console.WriteLine($"- End Cell   : {CellsHelper.CellIndexToName(area.EndRow, area.EndColumn)}");
            Console.WriteLine($"- Is Area    : {area.IsArea}");

            // ------------------------------------------------------------
            // Obtain a single cell value using GetValue(rowOffset, colOffset)
            // ------------------------------------------------------------
            // Offsets are zero‑based from the top‑left corner of the area.
            // Example: offset (0,1) points to the cell in the first row,
            // second column of the area (B1 in the A1:B2 range).
            int rowOffset = 0;
            int colOffset = 1;

            object value = area.GetValue(rowOffset, colOffset);

            // The method may return error strings "#REF!" or "#N/A"
            if (value is string error && (error == "#REF!" || error == "#N/A"))
            {
                Console.WriteLine($"GetValue returned an error: {error}");
            }
            else
            {
                Console.WriteLine($"Value at offset ({rowOffset},{colOffset}) is: {value}");
            }

            // ------------------------------------------------------------
            // Demonstrate handling of an out‑of‑range offset
            // ------------------------------------------------------------
            try
            {
                object outOfRange = area.GetValue(10, 10);
                Console.WriteLine($"Out‑of‑range GetValue returned: {outOfRange}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception when accessing out‑of‑range offset: {ex.Message}");
            }
        }
    }
}
