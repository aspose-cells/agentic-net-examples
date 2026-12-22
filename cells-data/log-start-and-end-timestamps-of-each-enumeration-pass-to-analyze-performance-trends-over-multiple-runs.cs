using System;
using System.Collections.Generic;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load an existing workbook (use provided load rule)
        Workbook workbook = new Workbook("input.xlsx");

        // List to store timestamp logs
        List<string> log = new List<string>();

        // Enumerate each worksheet and log start/end timestamps
        for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
        {
            DateTime startTime = DateTime.Now;
            log.Add($"Worksheet {wsIndex} enumeration start: {startTime:O}");

            // Example enumeration pass: iterate through rows of the worksheet
            Worksheet sheet = workbook.Worksheets[wsIndex];
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow; // last row with data

            for (int row = 0; row <= maxRow; row++)
            {
                // Dummy operation to simulate work during enumeration
                var value = cells[row, 0].Value;
            }

            DateTime endTime = DateTime.Now;
            log.Add($"Worksheet {wsIndex} enumeration end: {endTime:O}");
        }

        // Save the workbook (use provided save rule)
        workbook.Save("output.xlsx");

        // Output the collected timestamps
        foreach (string entry in log)
        {
            Console.WriteLine(entry);
        }
    }
}