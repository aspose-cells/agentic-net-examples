// Title: Define a dynamic named range using an INDEX formula that references a row‑index cell with Aspose.Cells for .NET (C#)
// Common Searches: how to create a named range that uses INDEX and a cell reference in Aspose.Cells C# | using a cell value as the row argument for INDEX in a named range with Aspose.Cells | dynamic Excel named range driven by another cell using Aspose.Cells for .NET | assigning an INDEX formula to a workbook name programmatically in C# | calculate workbook formulas after adding a dynamic named range in Aspose.Cells
// Tags: create named range with INDEX formula Aspose.Cells | dynamic range based on cell value C# | programmatic formula assignment to name Aspose.Cells | calculate workbook after adding names Aspose.Cells | save workbook as XLSX using Aspose.Cells | reference worksheet cells in named range formula

using System;
using Aspose.Cells;

// The example creates a new workbook, fills A2:A10 with numeric data, stores a row selector in B1, defines a named range "DynamicValue" whose RefersTo formula uses INDEX(Data!$A$2:$A$10, Data!$B$1), inserts the name into cell C1, forces formula calculation, prints the selector and result, and saves the file as DynamicNamedRange.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate column A with sample numeric data (A2:A10)
            for (int i = 0; i < 9; i++)
            {
                // Values: 10, 20, 30, ... 90
                sheet.Cells[i + 1, 0].PutValue((i + 1) * 10);
            }

            // Cell B1 will hold the row index that the INDEX function will use
            // For example, set it to 3 to retrieve the 3rd element of the range (value 30)
            sheet.Cells["B1"].PutValue(3);

            // Define a named range "DynamicValue" whose formula uses INDEX.
            // The formula: =INDEX(Data!$A$2:$A$10, Data!$B$1)
            // This returns the value from column A whose position is specified in B1.
            int nameIndex = workbook.Worksheets.Names.Add("DynamicValue");
            Name dynamicName = workbook.Worksheets.Names[nameIndex];
            dynamicName.RefersTo = "=INDEX(Data!$A$2:$A$10, Data!$B$1)";

            // Use the named range in a cell formula (C1) to display the dynamic result
            sheet.Cells["C1"].Formula = "=DynamicValue";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Output the result to the console
            Console.WriteLine("Value in B1 (row selector): " + sheet.Cells["B1"].IntValue);
            Console.WriteLine("Dynamic value retrieved via named range (C1): " + sheet.Cells["C1"].Value);

            // Save the workbook to verify the result in Excel
            string outputPath = "DynamicNamedRange.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
