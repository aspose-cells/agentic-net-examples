using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsSeriesDataLabelNumberFormat
{
    class Program
    {
        /// <summary>
        /// Links each series' data label number format to the number format of its source data column.
        /// </summary>
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Iterate through all worksheets
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // Iterate through all charts on the worksheet
                foreach (Chart chart in ws.Charts)
                {
                    Console.WriteLine($"Processing chart \"{chart.Name}\" on sheet \"{ws.Name}\".");

                    // Iterate through each series in the chart
                    foreach (Series series in chart.NSeries)
                    {
                        // The series must have a data range (Values) defined
                        if (string.IsNullOrEmpty(series.Values))
                        {
                            Console.WriteLine($"Series \"{series.Name}\" has no Values range. Skipping.");
                            continue;
                        }

                        // Determine the worksheet that actually contains the source range.
                        // The range string may be in the form "Sheet1!$B$2:$B$5" or just "$B$2:$B$5".
                        string rangeStr = series.Values;
                        string sourceSheetName = ws.Name; // default to current sheet
                        string addressPart = rangeStr;

                        int exclPos = rangeStr.IndexOf('!');
                        if (exclPos > -1)
                        {
                            sourceSheetName = rangeStr.Substring(0, exclPos).Trim('\'');
                            addressPart = rangeStr.Substring(exclPos + 1);
                        }

                        // Get the worksheet that holds the source data.
                        Worksheet sourceSheet = workbook.Worksheets[sourceSheetName];
                        if (sourceSheet == null)
                        {
                            Console.WriteLine($"Unable to locate source sheet \"{sourceSheetName}\" for series \"{series.Name}\". Skipping.");
                            continue;
                        }

                        // Create a Range object for the source values.
                        Aspose.Cells.Range sourceRange;
                        try
                        {
                            sourceRange = sourceSheet.Cells.CreateRange(addressPart);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to create range \"{addressPart}\" on sheet \"{sourceSheetName}\": {ex.Message}");
                            continue;
                        }

                        // Use the first cell in the range to infer the number format.
                        Cell firstCell = sourceRange[0, 0];
                        Style cellStyle = firstCell.GetStyle();

                        // Determine the number format string.
                        string numberFormat = cellStyle.Custom;
                        if (string.IsNullOrEmpty(numberFormat))
                        {
                            // If no custom format, fall back to built‑in number format code.
                            numberFormat = GetBuiltInNumberFormatString(cellStyle.Number);
                        }

                        // Apply the format to the series' data labels.
                        try
                        {
                            series.DataLabels.NumberFormat = numberFormat;
                            series.DataLabels.NumberFormatLinked = false; // ensure the custom format is used
                            Console.WriteLine($"Series \"{series.Name}\": DataLabels.NumberFormat set to \"{numberFormat}\".");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to set DataLabels.NumberFormat for series \"{series.Name}\": {ex.Message}");
                        }
                    }
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook to \"{outputPath}\": {ex.Message}");
            }
        }

        /// <summary>
        /// Returns an Excel number format string for a given built‑in number format code.
        /// This method covers the most common built‑in formats; for others the code is returned as a string.
        /// </summary>
        private static string GetBuiltInNumberFormatString(int numberCode)
        {
            switch (numberCode)
            {
                case 0:  // General
                    return "General";
                case 1:  // Integer (0)
                case 2:  // Decimal (0.00)
                    return "0";
                case 3:  // Decimal with thousands separator
                    return "#,##0";
                case 4:  // Decimal with thousands separator and two decimals
                    return "#,##0.00";
                case 5:  // Currency
                case 6:
                case 7:
                case 8:
                    return "\"$\"#,##0.00;[Red]\"$\"#,##0.00";
                case 9:  // Percentage
                case 10:
                    return "0%";
                case 11: // Scientific
                    return "0.00E+00";
                case 14: // Date
                case 15:
                case 16:
                case 17:
                    return "mm-dd-yy";
                case 18: // Time
                case 19:
                case 20:
                case 21:
                    return "hh:mm:ss";
                case 22: // DateTime
                    return "mm-dd-yy hh:mm";
                default:
                    // Fallback: return the numeric code as a string.
                    return numberCode.ToString();
            }
        }
    }
}