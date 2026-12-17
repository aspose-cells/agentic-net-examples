// Title: Insert a per‑row multiplication formula (Quantity × Unit Price) into an Excel worksheet using Aspose.Cells for C#
// Common Searches: how to add a multiplication formula to each row with Aspose.Cells C# | Aspose.Cells C# set formula for total column based on quantity and unit price | programmatically calculate total column in Excel using Aspose.Cells .NET | using CellsHelper to build A1 addresses for formulas in Aspose.Cells | apply per‑row formulas and evaluate them with Aspose.Cells C#
// Tags: insert per-row multiplication formula Aspose.Cells | calculate total column Excel Aspose.Cells C# | A1 address generation CellsHelper Aspose.Cells | evaluate formulas workbook.CalculateFormula Aspose.Cells | set cell formula programmatically .NET | populate random data Aspose.Cells example

using System;
using Aspose.Cells;

namespace AsposeCellsFormulaExample
{
    // The example creates a new workbook, adds Quantity, Unit Price, and Total headers, fills random data, inserts a per‑row formula that multiplies Quantity by Unit Price using A1‑style addresses, evaluates all formulas, and saves the file as FormulaTotalExample.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Define column indexes
            const int quantityCol = 0;   // Column A
            const int unitPriceCol = 1; // Column B
            const int totalCol = 2;     // Column C

            // Write header row
            cells[0, quantityCol].PutValue("Quantity");
            cells[0, unitPriceCol].PutValue("Unit Price");
            cells[0, totalCol].PutValue("Total");

            // Sample data rows (you can adjust the number of rows as needed)
            int dataRowCount = 5;
            Random rnd = new Random();

            for (int i = 1; i <= dataRowCount; i++)
            {
                // Random quantity between 1 and 20
                int quantity = rnd.Next(1, 21);
                // Random unit price between 5.0 and 50.0
                double unitPrice = Math.Round(rnd.NextDouble() * 45 + 5, 2);

                cells[i, quantityCol].PutValue(quantity);
                cells[i, unitPriceCol].PutValue(unitPrice);
            }

            // Insert formula for each data row to calculate Total = Quantity * Unit Price
            for (int i = 1; i <= dataRowCount; i++)
            {
                // Build the A1‑style address for the current row
                string quantityCell = CellsHelper.CellIndexToName(quantityCol, i);
                string unitPriceCell = CellsHelper.CellIndexToName(unitPriceCol, i);
                // Set the formula in the Total column
                cells[i, totalCol].Formula = $"={quantityCell}*{unitPriceCell}";
            }

            // Calculate all formulas so that the Total column contains actual values
            workbook.CalculateFormula();

            // Save the workbook to a file
            string outputPath = "FormulaTotalExample.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Press any key to exit.");
            Console.ReadKey();
        }
    }
}
