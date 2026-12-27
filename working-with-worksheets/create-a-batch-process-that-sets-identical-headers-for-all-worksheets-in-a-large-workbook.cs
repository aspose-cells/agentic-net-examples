using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace BatchHeaderSetter
{
    class Program
    {
        /// <summary>
        /// Entry point of the batch process.
        /// Expected arguments:
        ///   0 - Path to the source workbook (required)
        ///   1 - Path to the destination workbook (optional; if omitted, source file will be overwritten)
        ///   2 - Comma‑separated list of header values (optional; if omitted, a default header is used)
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: BatchHeaderSetter <sourceFilePath> [destFilePath] [header1,header2,...]");
                    return;
                }

                string sourcePath = args[0];
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Source file not found – {sourcePath}");
                    return;
                }

                string destPath = args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1])
                    ? args[1]
                    : sourcePath; // overwrite if no destination supplied

                // Determine header values
                string[] headers;
                if (args.Length >= 3 && !string.IsNullOrWhiteSpace(args[2]))
                {
                    headers = args[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                }
                else
                {
                    // Default header – can be adjusted as needed
                    headers = new[] { "ID", "Name", "Date", "Amount", "Status" };
                }

                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded workbook: {sourcePath}");
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");

                // Apply identical headers to every worksheet
                SetHeadersForAllWorksheets(workbook, headers);

                // Save the modified workbook
                workbook.Save(destPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {destPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Sets the same header row (row 0) on every worksheet in the workbook.
        /// </summary>
        /// <param name="workbook">The workbook to modify.</param>
        /// <param name="headerValues">Array of header strings. Each element will be placed in successive columns starting at column A.</param>
        private static void SetHeadersForAllWorksheets(Workbook workbook, string[] headerValues)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (headerValues == null) throw new ArgumentNullException(nameof(headerValues));

            // Iterate through all worksheets
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;

                // Write each header value into the first row (row index 0)
                for (int col = 0; col < headerValues.Length; col++)
                {
                    cells[0, col].PutValue(headerValues[col]);
                }

                // Optional: Apply a style to the header row for better visibility
                ApplyHeaderStyle(cells, headerValues.Length);
            }

            Console.WriteLine($"Headers applied to {workbook.Worksheets.Count} worksheets.");
        }

        /// <summary>
        /// Applies a simple bold style with background color to the header row.
        /// </summary>
        /// <param name="cells">The Cells collection of a worksheet.</param>
        /// <param name="headerColumnCount">Number of columns that contain header text.</param>
        private static void ApplyHeaderStyle(Cells cells, int headerColumnCount)
        {
            // Create a style once and reuse it for all header cells in the current worksheet
            Style headerStyle = cells[0, 0].GetStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;

            // Apply the style to each header cell
            for (int col = 0; col < headerColumnCount; col++)
            {
                cells[0, col].SetStyle(headerStyle);
            }

            // Freeze the header row so it stays visible when scrolling
            Worksheet sheet = cells[0, 0].Worksheet;
            sheet.FreezePanes(1, 0, 1, 0);
        }
    }
}