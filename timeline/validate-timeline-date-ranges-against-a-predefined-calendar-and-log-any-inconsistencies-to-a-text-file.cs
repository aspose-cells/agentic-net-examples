// Title: Validate Excel timeline dates against a predefined calendar and log mismatches using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells validate start and end dates in Excel against an allowed calendar | How to log timeline date mismatches from an Excel workbook to a text file with Aspose.Cells | Check if Excel timeline rows contain dates outside a custom calendar using Aspose.Cells | Read allowed dates from a second Excel file and compare with timeline sheet in C# | Detect start date later than end date in Excel rows with Aspose.Cells
// Tags: Aspose.Cells hashset calendar dates lookup | Excel timeline date range verification in .NET | write validation results to plain text using Aspose.Cells | cross‑workbook date comparison using Aspose.Cells | detect chronological order violations in Excel using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace TimelineValidator
{
    // The program loads a timeline workbook and a calendar workbook with Aspose.Cells, builds a HashSet of permitted dates from the calendar sheet, iterates each timeline row to ensure start and end dates exist in the allowed set and that the start is not later than the end, collects any issues, and writes a detailed report of inconsistencies to a specified text file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments.
            string timelinePath = "TimelineData.xlsx";
            string calendarPath = "AllowedCalendar.xlsx";
            string logPath = "Inconsistencies.txt";

            try
            {
                // Verify that input files exist before attempting to load them.
                if (!File.Exists(timelinePath))
                    throw new FileNotFoundException($"Timeline file not found: {timelinePath}");
                if (!File.Exists(calendarPath))
                    throw new FileNotFoundException($"Calendar file not found: {calendarPath}");

                // Load the workbook that contains the timeline date ranges.
                Workbook timelineWb = new Workbook(timelinePath);
                Worksheet timelineWs = timelineWb.Worksheets[0]; // assume first sheet
                Cells timelineCells = timelineWs.Cells;

                // Load the workbook that defines the allowed calendar dates.
                Workbook calendarWb = new Workbook(calendarPath);
                Worksheet calendarWs = calendarWb.Worksheets[0];
                Cells calendarCells = calendarWs.Cells;

                // Build a HashSet of allowed dates for fast lookup.
                HashSet<DateTime> allowedDates = BuildAllowedDateSet(calendarCells);

                // Validate each row in the timeline sheet.
                List<string> inconsistencies = ValidateTimelineRows(timelineCells, allowedDates);

                // Write results to the log file.
                WriteLog(logPath, inconsistencies);

                Console.WriteLine($"Validation completed. {inconsistencies.Count} inconsistency(ies) logged to '{logPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
            }
        }

        // Helper to determine if a cell is effectively empty.
        private static bool IsCellEmpty(Cell cell)
        {
            if (cell == null) return true;
            return cell.Type == CellValueType.IsNull ||
                   (cell.Type == CellValueType.IsString && string.IsNullOrWhiteSpace(cell.StringValue));
        }

        private static HashSet<DateTime> BuildAllowedDateSet(Cells calendarCells)
        {
            var set = new HashSet<DateTime>();
            int row = 0;
            while (true)
            {
                Cell cell = calendarCells[row, 0]; // Column A

                // Stop when the cell is blank.
                if (IsCellEmpty(cell))
                    break;

                if (cell.Type == CellValueType.IsDateTime)
                {
                    set.Add(cell.DateTimeValue.Date);
                }
                else if (DateTime.TryParse(cell.StringValue, out DateTime parsed))
                {
                    set.Add(parsed.Date);
                }
                // Non‑date entries are ignored.
                row++;
            }
            return set;
        }

        private static List<string> ValidateTimelineRows(Cells timelineCells, HashSet<DateTime> allowedDates)
        {
            var issues = new List<string>();
            int row = 1; // Assuming row 0 contains headers.

            while (true)
            {
                Cell startCell = timelineCells[row, 1]; // Column B
                Cell endCell = timelineCells[row, 2];   // Column C

                // Stop when both start and end cells are blank.
                if (IsCellEmpty(startCell) && IsCellEmpty(endCell))
                    break;

                string identifier = timelineCells[row, 0].StringValue;
                if (string.IsNullOrWhiteSpace(identifier))
                    identifier = $"Row{row + 1}";

                // Validate start date.
                if (!IsCellDateValid(startCell, allowedDates, out string startMsg))
                {
                    issues.Add($"{identifier}: Start date issue – {startMsg}");
                }

                // Validate end date.
                if (!IsCellDateValid(endCell, allowedDates, out string endMsg))
                {
                    issues.Add($"{identifier}: End date issue – {endMsg}");
                }

                // Additional logical check: start should not be after end.
                if (IsCellDateValid(startCell, out DateTime startDt) && IsCellDateValid(endCell, out DateTime endDt))
                {
                    if (startDt > endDt)
                    {
                        issues.Add($"{identifier}: Start date {startDt:d} is after End date {endDt:d}.");
                    }
                }

                row++;
            }

            return issues;
        }

        private static bool IsCellDateValid(Cell cell, HashSet<DateTime> allowedDates, out string message)
        {
            if (IsCellEmpty(cell))
            {
                message = "Cell is empty.";
                return false;
            }

            if (cell.Type == CellValueType.IsDateTime)
            {
                DateTime dt = cell.DateTimeValue.Date;
                if (allowedDates.Contains(dt))
                {
                    message = string.Empty;
                    return true;
                }
                message = $"Date {dt:d} is not in the allowed calendar.";
                return false;
            }

            // Attempt to parse string values.
            if (DateTime.TryParse(cell.StringValue, out DateTime parsed))
            {
                DateTime dt = parsed.Date;
                if (allowedDates.Contains(dt))
                {
                    message = string.Empty;
                    return true;
                }
                message = $"Date {dt:d} is not in the allowed calendar.";
                return false;
            }

            message = $"Cell does not contain a recognizable date (value: '{cell.StringValue}').";
            return false;
        }

        /// <summary>
        /// Overload used for internal logical checks where calendar membership is not required.
        /// </summary>
        private static bool IsCellDateValid(Cell cell, out DateTime date)
        {
            date = default;
            if (IsCellEmpty(cell))
                return false;

            if (cell.Type == CellValueType.IsDateTime)
            {
                date = cell.DateTimeValue.Date;
                return true;
            }

            if (DateTime.TryParse(cell.StringValue, out DateTime parsed))
            {
                date = parsed.Date;
                return true;
            }

            return false;
        }

        /// <summary>
        /// Writes the list of inconsistency messages to a text file.
        /// </summary>
        private static void WriteLog(string logPath, List<string> messages)
        {
            try
            {
                using (StreamWriter writer = new StreamWriter(logPath, false))
                {
                    if (messages.Count == 0)
                    {
                        writer.WriteLine("No inconsistencies found. All timeline dates conform to the predefined calendar.");
                    }
                    else
                    {
                        writer.WriteLine($"Found {messages.Count} inconsistency(ies):");
                        writer.WriteLine(new string('-', 50));
                        foreach (string msg in messages)
                        {
                            writer.WriteLine(msg);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to write log file '{logPath}': {ex.Message}");
            }
        }
    }
}
