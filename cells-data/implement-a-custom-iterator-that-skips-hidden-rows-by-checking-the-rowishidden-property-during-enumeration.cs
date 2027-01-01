using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Ensure the input file exists; if not, create a new workbook with a single sheet.
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook();
                workbook.Worksheets[0].Name = "Sheet1";
            }

            Worksheet sheet = workbook.Worksheets[0];

            // Iterate only over visible rows using the custom iterator
            foreach (Row row in GetVisibleRows(sheet))
            {
                // Write a marker in the first cell of each visible row
                sheet.Cells[row.Index, 0].PutValue("Processed");
            }

            // Save the workbook
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Custom iterator that skips hidden rows
    static IEnumerable<Row> GetVisibleRows(Worksheet worksheet)
    {
        // Enumerate all rows in the worksheet
        foreach (Row row in worksheet.Cells.Rows)
        {
            // Skip rows that are hidden
            if (row.IsHidden)
                continue;

            // Return only visible rows
            yield return row;
        }
    }
}