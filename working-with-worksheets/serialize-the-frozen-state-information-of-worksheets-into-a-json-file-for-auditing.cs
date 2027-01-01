using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the workbook that will be audited.
        const string inputFile = "input.xlsx";

        // Path where the JSON audit file will be written.
        const string outputFile = "worksheet_frozen_state.json";

        // Verify that the input workbook exists.
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: The file '{inputFile}' does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);

            // Prepare a collection that will hold the frozen‑pane information for each worksheet.
            var frozenStateList = new List<object>();

            // Iterate through all worksheets in the workbook.
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];

                // Capture the pane state.
                string paneState = sheet.PaneState.ToString();

                // Determine frozen rows/columns when the pane is frozen.
                int? frozenRows = null;
                int? frozenColumns = null;

                if (sheet.PaneState == PaneStateType.Frozen ||
                    sheet.PaneState == PaneStateType.FrozenSplit)
                {
                    frozenRows = sheet.FirstVisibleRow;
                    frozenColumns = sheet.FirstVisibleColumn;
                }

                // Build an anonymous object that represents the frozen‑pane state for this sheet.
                var sheetInfo = new
                {
                    WorksheetName = sheet.Name,
                    PaneState = paneState,
                    FrozenRows = frozenRows,
                    FrozenColumns = frozenColumns
                };

                frozenStateList.Add(sheetInfo);
            }

            // Serialize the collection to JSON using System.Text.Json.
            string json;
            try
            {
                json = JsonSerializer.Serialize(frozenStateList, new JsonSerializerOptions { WriteIndented = true });
            }
            catch (Exception serEx)
            {
                Console.WriteLine("Error during JSON serialization:");
                Console.WriteLine(serEx.Message);
                return;
            }

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Write the JSON to the output file.
            try
            {
                File.WriteAllText(outputFile, json);
                Console.WriteLine($"Frozen pane information has been written to '{outputFile}'.");
            }
            catch (Exception writeEx)
            {
                Console.WriteLine("Error writing JSON to file:");
                Console.WriteLine(writeEx.Message);
            }
        }
        catch (Exception ex)
        {
            // Report any exception (e.g., file format issues, licensing problems).
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}