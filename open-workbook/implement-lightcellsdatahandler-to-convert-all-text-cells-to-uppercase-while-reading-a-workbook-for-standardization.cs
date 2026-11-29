// Title: Convert all text cells to uppercase with a custom LightCellsDataProvider in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells LightCellsDataProvider example to uppercase all string cells while saving | How to transform Excel text to uppercase using LightCells mode in Aspose.Cells .NET | Custom LightCellsDataHandler for standardizing cell text case in a workbook | Uppercase conversion of string values during Aspose.Cells workbook save with LightCells | Using LightCellsDataProvider to modify cell values on the fly in C#
// Tags: uppercase text cells LightCellsDataProvider | Aspose.Cells LightCells mode text transformation | C# custom LightCellsDataHandler for string values | save workbook with uppercase conversion Aspose.Cells | Excel cell value manipulation LightCells .NET | standardize cell case using LightCellsDataProvider

using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsUpperCaseDemo
{
    // Custom LightCellsDataProvider that converts all string cell values to uppercase
    // The example defines UpperCaseLightCellsDataProvider, a custom LightCellsDataProvider that iterates every sheet, row, and cell, detects string cells, converts their content to upper‑case with ToUpperInvariant, and writes the value back via PutValue. The workbook is loaded normally and saved using XlsSaveOptions with this provider, producing an output file where all text cells are standardized to uppercase.
    public class UpperCaseLightCellsDataProvider : LightCellsDataProvider
    {
        // Indicates that string values should be gathered for processing
        public bool IsGatherString()
        {
            return true;
        }

        // Return -1 to let Aspose.Cells iterate over all rows automatically
        public int NextRow()
        {
            return -1; // Process all rows
        }

        // Return -1 to let Aspose.Cells iterate over all cells automatically
        public int NextCell()
        {
            return -1; // Process all cells
        }

        // Called when a new sheet is about to be processed.
        // Return true to process the sheet, false to skip it.
        public bool StartSheet(int sheetIndex)
        {
            return true; // Process every sheet
        }

        // Called at the beginning of each row. No special handling needed.
        public void StartRow(Row row)
        {
            // No row-level initialization required.
        }

        // Called for each cell. Convert string values to uppercase.
        public void StartCell(Cell cell)
        {
            // Ensure the cell contains a string value.
            if (cell.Type == CellValueType.IsString && cell.Value != null)
            {
                string original = cell.StringValue;
                if (!string.IsNullOrEmpty(original))
                {
                    string upper = original.ToUpperInvariant();
                    // Update the cell with the uppercase string.
                    cell.PutValue(upper);
                }
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            string inputPath = "input.xlsx";
            string outputPath = "output_uppercase.xls";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook normally.
                Workbook workbook = new Workbook(inputPath);

                // Prepare save options with the custom LightCellsDataProvider.
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    LightCellsDataProvider = new UpperCaseLightCellsDataProvider()
                };

                // Save the workbook using LightCells mode; all text cells will be uppercased.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook has been saved to '{outputPath}' with all text cells converted to uppercase.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
