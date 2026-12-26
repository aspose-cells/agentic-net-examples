using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input Excel file. Adjust as needed.
        string inputPath = "input.xlsx";
        // Path to the output Excel file.
        string outputPath = "output_frozen.xlsx";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook from the file.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets in the workbook.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the number of rows that contain data.
                // MaxDataRow is zero‑based; add 1 to get the count.
                int usedRowCount = sheet.Cells.MaxDataRow + 1;

                // Apply freeze only if the worksheet has more than 100 rows.
                if (usedRowCount > 100)
                {
                    // Freeze the top row (row 1) so that it stays visible while scrolling.
                    // FreezePanes(string cellName, int freezedRows, int freezedColumns)
                    // "A2" means the freeze line is just above row 2 (i.e., row 1 is frozen).
                    sheet.FreezePanes("A2", 1, 0);
                    Console.WriteLine($"Applied freeze to worksheet \"{sheet.Name}\" (Rows: {usedRowCount}).");
                }
                else
                {
                    Console.WriteLine($"No freeze applied to worksheet \"{sheet.Name}\" (Rows: {usedRowCount}).");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}