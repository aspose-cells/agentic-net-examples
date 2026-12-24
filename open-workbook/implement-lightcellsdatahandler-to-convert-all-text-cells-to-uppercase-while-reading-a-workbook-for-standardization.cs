using System;
using System.IO;
using Aspose.Cells;

namespace LightCellsUpperCaseDemo
{
    // Custom LightCellsDataProvider that converts all text cell values to uppercase
    public class UpperCaseLightCellsDataProvider : LightCellsDataProvider
    {
        // Indicates that string values should be gathered (required for processing text)
        public bool IsGatherString()
        {
            return true;
        }

        // Return -1 to let Aspose.Cells handle default cell iteration
        public int NextCell()
        {
            return -1;
        }

        // Return -1 to let Aspose.Cells handle default row iteration
        public int NextRow()
        {
            return -1;
        }

        // Called for each cell that is about to be written out.
        // Here we convert string values to uppercase.
        public void StartCell(Cell cell)
        {
            // Process only cells that contain a plain string (not formulas)
            if (cell.Type == CellValueType.IsString)
            {
                string original = cell.StringValue;
                if (!string.IsNullOrEmpty(original))
                {
                    cell.PutValue(original.ToUpperInvariant());
                }
            }
        }

        // Called when a new row starts – no special handling needed.
        public void StartRow(Row row)
        {
            // No custom row logic required.
        }

        // Called when a new sheet starts. Return true to process the sheet.
        public bool StartSheet(int sheetIndex)
        {
            return true; // Process all sheets.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output_uppercase.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook normally
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine("Workbook loaded successfully.");

                // Prepare save options with the custom LightCellsDataProvider
                // OoxmlSaveOptions is appropriate for Xlsx output and supports LightCellsDataProvider
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
                {
                    LightCellsDataProvider = new UpperCaseLightCellsDataProvider()
                };

                // Save the workbook; the provider will modify cell values on the fly
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved with uppercase text cells to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                return;
            }

            // Optional: Load the saved workbook to demonstrate the transformation
            try
            {
                Workbook resultWorkbook = new Workbook(outputPath);
                Worksheet firstSheet = resultWorkbook.Worksheets[0];
                Console.WriteLine("Sample of transformed cells (first 5 rows, first 2 columns):");
                for (int row = 0; row < Math.Min(5, firstSheet.Cells.MaxDataRow + 1); row++)
                {
                    string colA = firstSheet.Cells[row, 0].StringValue;
                    string colB = firstSheet.Cells[row, 1].StringValue;
                    Console.WriteLine($"Row {row + 1}: A = '{colA}', B = '{colB}'");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while reading the result workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}