using Aspose.Cells;
using Aspose.Cells.Tables;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the list objects (tables) collection for the current worksheet
                ListObjectCollection tables = sheet.ListObjects;

                // Convert tables to ranges. Iterate backwards because conversion removes the table.
                for (int i = tables.Count - 1; i >= 0; i--)
                {
                    try
                    {
                        ListObject table = tables[i];
                        // Convert the table to a regular range using default conversion behavior
                        table.ConvertToRange();
                    }
                    catch (Exception exTable)
                    {
                        Console.WriteLine($"Failed to convert table on sheet \"{sheet.Name}\" at index {i}: {exTable.Message}");
                    }
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}