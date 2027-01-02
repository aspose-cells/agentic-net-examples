using System;
using System.Collections;
using Aspose.Cells;

namespace AsposeCellsArrayListRoundDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Prepare an ArrayList of decimal numbers (untrusted source simulation)
            ArrayList decimalNumbers = new ArrayList
            {
                123.4567m,
                45.6m,
                78.90123m,
                -12.3456m,
                0.1m
            };

            // Create a new workbook
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Import the ArrayList values into column A (starting at A1)
            for (int i = 0; i < decimalNumbers.Count; i++)
            {
                // Validate that the item is a decimal; otherwise skip or handle error
                if (decimalNumbers[i] is decimal decValue)
                {
                    // Put the raw value into the cell
                    cells[i, 0].PutValue(decValue);
                }
                else
                {
                    Console.WriteLine($"Item at index {i} is not a decimal. Skipping.");
                }
            }

            // Round each cell value to two decimal places and apply a number format
            for (int row = 0; row < decimalNumbers.Count; row++)
            {
                Cell cell = cells[row, 0];
                object raw = cell.Value;

                if (raw is decimal originalDecimal)
                {
                    // Round to two decimal places
                    decimal rounded = Math.Round(originalDecimal, 2, MidpointRounding.AwayFromZero);
                    cell.PutValue(rounded);

                    // Apply a number format that always shows two decimal places
                    Style style = cell.GetStyle();
                    style.Custom = "0.00";
                    cell.SetStyle(style);
                }
                else
                {
                    Console.WriteLine($"Cell {cell.Name} does not contain a decimal value. Current value: {raw}");
                }
            }

            // Save the workbook
            string outputPath = "RoundedNumbers.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            // Optional: display the rounded values in console
            Console.WriteLine("Rounded values written to the worksheet:");
            for (int row = 0; row < decimalNumbers.Count; row++)
            {
                Console.WriteLine($"Cell A{row + 1}: {cells[row, 0].StringValue}");
            }
        }
    }
}