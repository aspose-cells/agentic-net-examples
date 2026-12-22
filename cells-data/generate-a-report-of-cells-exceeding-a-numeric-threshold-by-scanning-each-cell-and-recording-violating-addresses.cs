using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.IO;

class ThresholdReport
{
    static void Main()
    {
        try
        {
            // Load the workbook using the provided load rule
            Workbook workbook = LoadWorkbook("input.xlsx");

            // Define the numeric threshold
            double threshold = 100.0;

            // List to collect addresses of cells that exceed the threshold
            List<string> violatingAddresses = new List<string>();

            // Scan each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Determine the used range of the current sheet
                Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                // Iterate through all cells in the used range
                for (int row = usedRange.FirstRow; row <= usedRange.FirstRow + usedRange.RowCount - 1; row++)
                {
                    for (int col = usedRange.FirstColumn; col <= usedRange.FirstColumn + usedRange.ColumnCount - 1; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // Process only numeric cells
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            double value = cell.DoubleValue;
                            if (value > threshold)
                            {
                                // Record the address in A1 style, prefixed with the sheet name
                                violatingAddresses.Add($"{sheet.Name}!{cell.Name}");
                            }
                        }
                    }
                }
            }

            // Create a new worksheet to hold the report
            int reportIndex = workbook.Worksheets.Add();
            Worksheet reportSheet = workbook.Worksheets[reportIndex];
            reportSheet.Name = "ThresholdReport";

            // Write header row
            reportSheet.Cells[0, 0].PutValue("Violating Cell");
            reportSheet.Cells[0, 1].PutValue("Value");

            // Populate the report with collected addresses and their values
            for (int i = 0; i < violatingAddresses.Count; i++)
            {
                string fullAddress = violatingAddresses[i];
                int exclPos = fullAddress.IndexOf('!');
                string sheetName = fullAddress.Substring(0, exclPos);
                string cellName = fullAddress.Substring(exclPos + 1);

                Worksheet sourceSheet = workbook.Worksheets[sheetName];
                Cell sourceCell = sourceSheet.Cells[cellName];

                reportSheet.Cells[i + 1, 0].PutValue(fullAddress);
                reportSheet.Cells[i + 1, 1].PutValue(sourceCell.DoubleValue);
            }

            // Save the workbook using the provided save rule
            SaveWorkbook(workbook, "output.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Load rule placeholder – actual implementation supplied by the rule set
    static Workbook LoadWorkbook(string path)
    {
        if (!File.Exists(path))
            throw new FileNotFoundException($"Input file not found: {path}");

        // Rule implementation will replace this placeholder
        return new Workbook(path);
    }

    // Save rule placeholder – actual implementation supplied by the rule set
    static void SaveWorkbook(Workbook workbook, string path)
    {
        // Ensure the directory exists
        string directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            Directory.CreateDirectory(directory);

        // Rule implementation will replace this placeholder
        workbook.Save(path);
    }
}