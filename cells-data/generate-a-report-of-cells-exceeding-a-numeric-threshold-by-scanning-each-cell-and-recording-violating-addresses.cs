// Title: Generate a CSV report of Excel cells that exceed a numeric threshold using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# scan workbook for values greater than a specified limit and export results to CSV | How to list cell addresses with numeric values above a threshold in an .xlsx file using Aspose.Cells | C# program that calculates formulas then finds cells exceeding a configurable number with Aspose.Cells | Create a violation report of cells over a given numeric value in Excel sheets using Aspose.Cells | Command‑line tool for detecting numeric threshold breaches in Excel workbooks with Aspose.Cells for .NET
// Tags: Aspose.Cells numeric threshold detection | export cell violations to CSV with .NET | calculate worksheet formulas Aspose.Cells | iterate used range cells Aspose.Cells | record sheet name and cell address Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CellThresholdScanner
{
    // The utility loads an Excel workbook with Aspose.Cells, forces formula calculation, iterates each worksheet's used range, captures numeric cells whose values exceed a configurable threshold, and writes a CSV file listing the sheet name, cell address, and offending value.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the input Excel file (required)
        /// args[1] – numeric threshold (optional, default = 100.0)
        /// args[2] – path to the output report file (optional, default = "ViolationsReport.csv")
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: CellThresholdScanner <input.xlsx> [threshold] [output.csv]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            double threshold = 100.0; // default threshold
            if (args.Length >= 2 && !double.TryParse(args[1], out threshold))
            {
                Console.WriteLine($"Warning: Unable to parse threshold \"{args[1]}\", using default {threshold}.");
            }

            string outputPath = args.Length >= 3 ? args[2] : "ViolationsReport.csv";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are calculated so we evaluate the resulting numeric values
                workbook.CalculateFormula();

                // Prepare a list to hold violation records
                List<ViolationRecord> violations = new List<ViolationRecord>();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning empty rows/columns
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip null cells (no data)
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            // We are interested only in numeric values (including results of formulas)
                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                double value = cell.DoubleValue;
                                if (value > threshold)
                                {
                                    violations.Add(new ViolationRecord
                                    {
                                        SheetName = sheet.Name,
                                        CellAddress = cell.Name, // e.g., "B5"
                                        CellValue = value
                                    });
                                }
                            }
                        }
                    }
                }

                // Write the report
                WriteReport(outputPath, violations);
                Console.WriteLine($"Scanning completed. {violations.Count} violation(s) found.");
                Console.WriteLine($"Report saved to \"{Path.GetFullPath(outputPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Writes the list of violations to a CSV file.
        /// </summary>
        /// <param name="filePath">Destination file path.</param>
        /// <param name="records">Collection of violation records.</param>
        private static void WriteReport(string filePath, List<ViolationRecord> records)
        {
            using (StreamWriter writer = new StreamWriter(filePath, false))
            {
                // Header
                writer.WriteLine("SheetName,CellAddress,CellValue");

                // Data rows
                foreach (var rec in records)
                {
                    // Escape commas in sheet names if any
                    string sheet = rec.SheetName?.Replace(",", "\\,");
                    writer.WriteLine($"{sheet},{rec.CellAddress},{rec.CellValue}");
                }
            }
        }

        /// <summary>
        /// Simple DTO to hold information about a cell that violates the threshold.
        /// </summary>
        private class ViolationRecord
        {
            public string SheetName { get; set; }
            public string CellAddress { get; set; }
            public double CellValue { get; set; }
        }
    }
}
