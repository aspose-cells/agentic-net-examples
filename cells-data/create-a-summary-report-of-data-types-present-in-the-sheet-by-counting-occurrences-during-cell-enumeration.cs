// Title: Count Excel cell data types and write a summary worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to get a count of each CellValueType in an Excel workbook with Aspose.Cells C# | Aspose.Cells enumerate used range and summarize cell data types | create a summary sheet that lists cell type frequencies in .NET | C# Aspose.Cells generate data type distribution report for Excel file | count numeric, string, boolean, and date cells using Aspose.Cells API
// Tags: enumerate used cells CellValueType Aspose.Cells | cell data type frequency report Excel .NET | add summary worksheet with type counts Aspose.Cells | calculate formulas prior to type detection C# | dictionary based CellValueType aggregation Aspose

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CellDataTypeSummary
{
    // The program loads an existing workbook (or creates a sample one), iterates over all used cells in the first worksheet, counts occurrences of each CellValueType, prints the counts to the console, creates a new worksheet named "Summary" containing the type and count, and saves the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if the file exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Created a sample workbook in memory.");
                }

                // Use the first worksheet for analysis
                Worksheet sheet = workbook.Worksheets[0];

                // Dictionary to hold counts for each CellValueType
                Dictionary<CellValueType, int> typeCounts = new Dictionary<CellValueType, int>();

                // Determine the used range
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                // Enumerate cells within the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        CellValueType valueType = cell.Type; // Correct property to obtain cell value type

                        // Increment count for this value type
                        if (typeCounts.ContainsKey(valueType))
                            typeCounts[valueType]++;
                        else
                            typeCounts[valueType] = 1;
                    }
                }

                // Output the summary to console
                Console.WriteLine("\n=== Cell Data Type Summary ===");
                foreach (var kvp in typeCounts)
                {
                    Console.WriteLine($"{kvp.Key}: {kvp.Value}");
                }

                // Write the summary into a new worksheet named "Summary"
                WriteSummaryWorksheet(workbook, typeCounts);

                // Save the workbook with the summary sheet
                workbook.Save(outputPath);
                Console.WriteLine($"\nSummary written to worksheet \"Summary\" and workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Text
            ws.Cells["A1"].PutValue("Hello");
            ws.Cells["A2"].PutValue("World");

            // Numbers
            ws.Cells["B1"].PutValue(123);
            ws.Cells["B2"].PutValue(45.67);

            // Boolean
            ws.Cells["C1"].PutValue(true);
            ws.Cells["C2"].PutValue(false);

            // DateTime
            ws.Cells["D1"].PutValue(DateTime.Now);
            ws.Cells["D2"].PutValue(new DateTime(2020, 1, 1));

            // Formula (numeric result)
            ws.Cells["E1"].Formula = "=B1+100";

            // Formula (string result)
            ws.Cells["E2"].Formula = "\"Result: \" & A1";

            // Error (division by zero)
            ws.Cells["F1"].Formula = "=1/0";

            // Blank cell (explicitly left empty) – no value assigned

            // Calculate formulas so that Type reflects the evaluated result
            wb.CalculateFormula();

            return wb;
        }

        private static void WriteSummaryWorksheet(Workbook workbook, Dictionary<CellValueType, int> counts)
        {
            try
            {
                // Remove existing "Summary" sheet if it exists
                Worksheet existingSheet = workbook.Worksheets["Summary"];
                if (existingSheet != null)
                {
                    int existingIndex = existingSheet.Index;
                    workbook.Worksheets.RemoveAt(existingIndex);
                }

                // Add new sheet
                Worksheet summarySheet = workbook.Worksheets.Add("Summary");
                Cells cells = summarySheet.Cells;

                // Header
                cells[0, 0].PutValue("Cell Value Type");
                cells[0, 1].PutValue("Count");

                // Apply bold style to header
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                cells[0, 0].SetStyle(headerStyle);
                cells[0, 1].SetStyle(headerStyle);

                int row = 1;
                foreach (var kvp in counts)
                {
                    cells[row, 0].PutValue(kvp.Key.ToString());
                    cells[row, 1].PutValue(kvp.Value);
                    row++;
                }

                // Auto-fit columns for better readability
                summarySheet.AutoFitColumns();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while writing summary worksheet: {ex.Message}");
            }
        }
    }
}
