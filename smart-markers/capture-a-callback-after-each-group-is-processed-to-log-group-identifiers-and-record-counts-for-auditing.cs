// Title: Log Sparkline Group IDs and Record Counts with a Callback while Processing Worksheets using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells callback to log sparkline group index and count | how to audit sparkline groups in an Excel workbook using Aspose.Cells | record number of sparklines per group with Aspose.Cells C# example | process sparkline groups and write audit log file in .NET | calculate formulas before logging sparkline groups Aspose.Cells
// Tags: Aspose.Cells sparkline group processing | C# callback for sparkline group audit | Excel worksheet sparkline group enumeration | log sparkline group identifiers Aspose.Cells | record count per sparkline group .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsGroupCallbackDemo
{
    // The sample loads an Excel workbook (or creates one with sample sparkline groups), iterates each worksheet, and for every sparkline group recalculates formulas, determines the number of sparklines, and invokes a supplied Action<int,int> callback. The callback writes the worksheet name, group index, and record count to a timestamped audit log file, then the workbook is saved.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (replace with an actual file if you have one)
            const string inputPath = "InputWithSparklineGroups.xlsx";
            // Path to the output workbook
            const string outputPath = "OutputWithProcessedGroups.xlsx";
            // Path to the audit log file
            const string logPath = "GroupProcessingAudit.log";

            try
            {
                // Ensure the log file is clean at start
                if (File.Exists(logPath))
                    File.Delete(logPath);

                // Load workbook – if the file does not exist we create a sample workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine("Created a sample workbook with sparkline groups.");
                }

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\"...");
                    ProcessSparklineGroups(sheet, (groupId, recordCount) =>
                    {
                        string logEntry = $"[{DateTime.UtcNow:O}] Worksheet: {sheet.Name}, GroupId: {groupId}, RecordCount: {recordCount}";
                        Console.WriteLine(logEntry);
                        File.AppendAllText(logPath, logEntry + Environment.NewLine);
                    });
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                Console.WriteLine($"Audit log written to \"{logPath}\".");
            }
            catch (Exception ex)
            {
                // Log unexpected errors – do not hide failures
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
            }
        }

        /// <summary>
        /// Iterates over all SparklineGroups in the given worksheet, performs a trivial
        /// operation (here we just ensure the group is refreshed), and invokes the supplied
        /// callback after each group is processed.
        /// </summary>
        /// <param name="sheet">Worksheet containing sparkline groups.</param>
        /// <param name="groupProcessedCallback">
        /// Callback receiving the group identifier (its index) and the number of sparklines in the group.
        /// </param>
        private static void ProcessSparklineGroups(Worksheet sheet, Action<int, int> groupProcessedCallback)
        {
            // SparklineGroups collection may be empty – handle gracefully
            if (sheet.SparklineGroups == null || sheet.SparklineGroups.Count == 0)
            {
                Console.WriteLine($"No sparkline groups found in worksheet \"{sheet.Name}\".");
                return;
            }

            // Iterate through each group
            for (int i = 0; i < sheet.SparklineGroups.Count; i++)
            {
                SparklineGroup group = sheet.SparklineGroups[i];

                // Example operation: recalculate the data range to ensure it reflects any changes.
                // This is a no‑op if the range hasn't changed, but demonstrates a place where
                // real processing could occur.
                try
                {
                    // Force a refresh of the sparkline data (Aspose.Cells automatically updates on save,
                    // but we call CalculateFormula to be explicit for any formula‑based data sources).
                    sheet.Workbook.CalculateFormula();
                }
                catch (Exception calcEx)
                {
                    // Log calculation errors but continue processing other groups
                    Console.Error.WriteLine($"Error calculating formulas for group {i} in worksheet \"{sheet.Name}\": {calcEx.Message}");
                }

                // Determine the number of sparklines (records) in this group
                int recordCount = group.Sparklines?.Count ?? 0;

                // Invoke the callback with group identifier and record count
                groupProcessedCallback?.Invoke(i, recordCount);
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a few sparkline groups.
        /// This method is used when no input file is supplied.
        /// </summary>
        /// <returns>A Workbook instance with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate sample numeric data in rows 1‑5, columns A‑D
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    ws.Cells[row, col].PutValue(new Random().Next(1, 100));
                }
            }

            // Define three sparkline groups with different types
            // Group 0 – Line sparklines for rows 0‑4
            CellArea lineArea = new CellArea { StartRow = 0, EndRow = 4, StartColumn = 4, EndColumn = 4 };
            int lineGroupIdx = ws.SparklineGroups.Add(SparklineType.Line, "A1:D1", false, lineArea);
            SparklineGroup lineGroup = ws.SparklineGroups[lineGroupIdx];
            for (int r = 0; r < 5; r++)
                lineGroup.Sparklines.Add($"A{r + 1}:D{r + 1}", r, 4);

            // Group 1 – Column sparklines for rows 0‑4
            CellArea columnArea = new CellArea { StartRow = 0, EndRow = 4, StartColumn = 5, EndColumn = 5 };
            int columnGroupIdx = ws.SparklineGroups.Add(SparklineType.Column, "A1:D1", false, columnArea);
            SparklineGroup columnGroup = ws.SparklineGroups[columnGroupIdx];
            for (int r = 0; r < 5; r++)
                columnGroup.Sparklines.Add($"A{r + 1}:D{r + 1}", r, 5);

            // Group 2 – Win/Loss sparklines for rows 0‑4
            CellArea winLossArea = new CellArea { StartRow = 0, EndRow = 4, StartColumn = 6, EndColumn = 6 };
            int winLossGroupIdx = ws.SparklineGroups.Add(SparklineType.WinLoss, "A1:D1", false, winLossArea);
            SparklineGroup winLossGroup = ws.SparklineGroups[winLossGroupIdx];
            for (int r = 0; r < 5; r++)
                winLossGroup.Sparklines.Add($"A{r + 1}:D{r + 1}", r, 6);

            return wb;
        }
    }
}
