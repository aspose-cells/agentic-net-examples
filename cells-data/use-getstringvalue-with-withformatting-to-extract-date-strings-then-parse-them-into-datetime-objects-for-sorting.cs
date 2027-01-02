using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsDateSortingDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates extracting formatted date strings from PivotItems using GetStringValue(),
        /// converting them to DateTime objects, sorting them, and writing the sorted list back to the workbook.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine input file path
            // -----------------------------------------------------------------
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Locate the first worksheet and its first pivot table
            // -----------------------------------------------------------------
            Worksheet worksheet = workbook.Worksheets[0];
            if (worksheet.PivotTables.Count == 0)
            {
                Console.WriteLine("No pivot tables found in the first worksheet.");
                return;
            }

            PivotTable pivotTable = worksheet.PivotTables[0];

            // -----------------------------------------------------------------
            // 4. Choose a field that contains date values.
            //    For this demo we assume the first row field holds dates.
            // -----------------------------------------------------------------
            if (pivotTable.RowFields.Count == 0)
            {
                Console.WriteLine("Pivot table does not contain any row fields.");
                return;
            }

            PivotField dateRowField = pivotTable.RowFields[0];
            PivotItemCollection pivotItems = dateRowField.PivotItems;

            // -----------------------------------------------------------------
            // 5. Extract formatted date strings using GetStringValue()
            // -----------------------------------------------------------------
            List<DateTime> dateValues = new List<DateTime>();
            List<string> unparsable = new List<string>();

            foreach (PivotItem item in pivotItems)
            {
                // Get the formatted string representation of the pivot item.
                string dateString = item.GetStringValue();

                if (string.IsNullOrWhiteSpace(dateString))
                    continue; // skip empty items

                // Try to parse using invariant culture; also try common date patterns.
                DateTime parsedDate;
                bool success = DateTime.TryParse(dateString, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out parsedDate);

                // If generic parse fails, attempt a few explicit patterns.
                if (!success)
                {
                    string[] patterns = {
                        "M/d/yyyy", "MM/dd/yyyy", "yyyy-MM-dd", "dd-MMM-yy",
                        "d-MMM-yy", "MMM-yy", "M/d/yy", "dd/MM/yyyy",
                        "yyyy/MM/dd", "M/d/yyyy h:mm tt", "M/d/yyyy HH:mm"
                    };

                    success = DateTime.TryParseExact(dateString, patterns,
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out parsedDate);
                }

                if (success)
                {
                    dateValues.Add(parsedDate);
                }
                else
                {
                    unparsable.Add(dateString);
                }
            }

            // -----------------------------------------------------------------
            // 6. Report any unparsable strings
            // -----------------------------------------------------------------
            if (unparsable.Count > 0)
            {
                Console.WriteLine("The following pivot items could not be parsed as dates:");
                foreach (var s in unparsable)
                {
                    Console.WriteLine($"  \"{s}\"");
                }
            }

            if (dateValues.Count == 0)
            {
                Console.WriteLine("No valid date values were extracted from the pivot items.");
                return;
            }

            // -----------------------------------------------------------------
            // 7. Sort the dates
            // -----------------------------------------------------------------
            List<DateTime> sortedDates = dateValues.OrderBy(d => d).ToList();

            // -----------------------------------------------------------------
            // 8. Write sorted dates to a new worksheet
            // -----------------------------------------------------------------
            const string sheetName = "SortedDates";
            int sheetIndex = workbook.Worksheets.Add();
            Worksheet sortedSheet = workbook.Worksheets[sheetIndex];
            sortedSheet.Name = sheetName;

            // Header
            sortedSheet.Cells["A1"].PutValue("Sorted Dates");
            Style headerStyle = sortedSheet.Cells["A1"].GetStyle();
            headerStyle.Font.IsBold = true;
            sortedSheet.Cells["A1"].SetStyle(headerStyle);

            // Write dates
            for (int i = 0; i < sortedDates.Count; i++)
            {
                Cell cell = sortedSheet.Cells[i + 1, 0]; // column A, rows start at 1 (row 2 in Excel)
                cell.PutValue(sortedDates[i]);

                // Apply a date format (e.g., "yyyy-MM-dd")
                Style dateStyle = cell.GetStyle();
                dateStyle.Custom = "yyyy-MM-dd";
                cell.SetStyle(dateStyle);
            }

            // Auto-fit column width
            sortedSheet.AutoFitColumn(0);

            // -----------------------------------------------------------------
            // 9. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sorted dates have been written to worksheet \"{sheetName}\" and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}