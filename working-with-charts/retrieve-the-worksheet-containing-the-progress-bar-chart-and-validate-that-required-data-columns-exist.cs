// Title: Locate the worksheet with a 'Progress Bar' chart and verify required column headers using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells find worksheet that contains a chart titled 'Progress Bar' | Aspose.Cells validate that columns Task, Start, Finish, and Progress exist in a worksheet | How to iterate through worksheets and charts in Aspose.Cells to locate a specific chart | Check for required headers in the first row of an Excel sheet using Aspose.Cells C# | Retrieve a chart by name or title and ensure its data columns are present with Aspose.Cells
// Tags: worksheet chart title search Aspose.Cells | header validation in Excel using Aspose.Cells | progress bar chart detection .NET | enumerate worksheets and charts Aspose.Cells | required column existence check Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an Excel workbook, scans each worksheet and its charts to find a chart whose name or title includes "Progress Bar", then examines the first row of that worksheet to confirm that the required headers "Task", "Start", "Finish", and "Progress" are present, reporting any missing columns.
class Program
{
    static void Main(string[] args)
    {
        // -----------------------------------------------------------------
        // 1. Load the workbook (path can be supplied as a command‑line argument)
        // -----------------------------------------------------------------
        string inputPath = args.Length > 0 ? args[0] : "ProgressBarWorkbook.xlsx";

        if (!System.IO.File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 2. Locate the worksheet that contains a chart whose name or title
        //    includes the phrase "Progress Bar"
        // -----------------------------------------------------------------
        Worksheet progressWorksheet = null;
        Chart progressChart = null;

        foreach (Worksheet ws in workbook.Worksheets)
        {
            foreach (Chart chart in ws.Charts)
            {
                string chartName = chart.Name ?? string.Empty;
                string chartTitle = chart.Title?.Text ?? string.Empty;

                if (chartName.IndexOf("Progress Bar", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    chartTitle.IndexOf("Progress Bar", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    progressWorksheet = ws;
                    progressChart = chart;
                    break;
                }
            }

            if (progressWorksheet != null)
                break;
        }

        if (progressWorksheet == null)
        {
            Console.Error.WriteLine("No worksheet containing a chart with \"Progress Bar\" in its name or title was found.");
            return;
        }

        Console.WriteLine($"Worksheet \"{progressWorksheet.Name}\" contains the Progress Bar chart (Chart name: \"{progressChart.Name}\").");

        // -----------------------------------------------------------------
        // 3. Validate that the required data columns exist in this worksheet.
        //    Adjust the requiredHeaders array to match the actual expectations.
        // -----------------------------------------------------------------
        string[] requiredHeaders = new[] { "Task", "Start", "Finish", "Progress" };

        Cells cells = progressWorksheet.Cells;
        int maxColumn = cells.MaxDataColumn; // Returns -1 if there is no data

        if (maxColumn < 0)
        {
            Console.Error.WriteLine("The worksheet does not contain any data columns.");
            return;
        }

        // Build a dictionary of header text found in the first row (row index 0)
        var headerLookup = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (int col = 0; col <= maxColumn; col++)
        {
            string header = cells[0, col].StringValue?.Trim();
            if (!string.IsNullOrEmpty(header) && !headerLookup.ContainsKey(header))
            {
                headerLookup[header] = col;
            }
        }

        bool allHeadersPresent = true;
        foreach (string required in requiredHeaders)
        {
            if (headerLookup.TryGetValue(required, out int colIndex))
            {
                Console.WriteLine($"Required column \"{required}\" found at column index {colIndex}.");
            }
            else
            {
                Console.Error.WriteLine($"Missing required column: \"{required}\".");
                allHeadersPresent = false;
            }
        }

        if (allHeadersPresent)
        {
            Console.WriteLine("Validation succeeded: all required data columns are present.");
        }
        else
        {
            Console.Error.WriteLine("Validation failed: one or more required columns are missing.");
        }
    }
}
