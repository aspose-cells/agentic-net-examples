using Aspose.Cells;
using System;
using System.IO;
using System.Text;

class Program
{
    static void Main()
    {
        const string inputFile = "input.xlsx";
        const string outputFile = "output.xlsx";

        try
        {
            // Verify that the input workbook exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputFile);
            Worksheet sheet = workbook.Worksheets[0];

            // Prepare a StringBuilder to concatenate values
            StringBuilder concatenated = new StringBuilder();

            // Iterate over all merged cell areas in the worksheet
            CellArea[] mergedAreas = sheet.Cells.GetMergedAreas();
            foreach (CellArea area in mergedAreas)
            {
                // Access the top‑left cell of the merged region
                Cell topLeft = sheet.Cells[area.StartRow, area.StartColumn];

                // Retrieve raw string value: formula text if present, otherwise the cell's string value
                string rawValue = topLeft.IsFormula ? topLeft.Formula : topLeft.StringValue;

                // Append non‑empty values to the result
                if (!string.IsNullOrEmpty(rawValue))
                {
                    concatenated.Append(rawValue);
                    concatenated.Append(' '); // optional separator
                }
            }

            // Write the concatenated string to a summary cell (e.g., B1)
            sheet.Cells["B1"].PutValue(concatenated.ToString().Trim());

            // Save the workbook with the new summary cell
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            // Handle unexpected errors
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}