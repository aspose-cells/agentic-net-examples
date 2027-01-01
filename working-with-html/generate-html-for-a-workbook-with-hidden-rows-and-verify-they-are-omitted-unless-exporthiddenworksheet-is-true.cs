using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHiddenRowsHtmlDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the generated HTML files
            const string htmlWithoutHidden = "Workbook_WithoutHiddenRows.html";
            const string htmlWithHidden = "Workbook_WithHiddenRows.html";

            Workbook workbook;
            try
            {
                // Create a new workbook and populate data
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill some rows with identifiable data
                sheet.Cells["A1"].PutValue("Visible Row 1");
                sheet.Cells["A2"].PutValue("Visible Row 2");
                sheet.Cells["A3"].PutValue("Hidden Row"); // This row will be hidden
                sheet.Cells["A4"].PutValue("Visible Row 3");

                // Hide the third row (index 2)
                sheet.Cells.Rows[2].IsHidden = true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating workbook: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 1. Export HTML with hidden rows omitted (default behavior)
            // -------------------------------------------------
            HtmlSaveOptions optionsOmitHidden = new HtmlSaveOptions
            {
                // ExportHiddenWorksheet = false omits hidden rows/worksheets
                ExportHiddenWorksheet = false,
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };

            try
            {
                workbook.Save(htmlWithoutHidden, optionsOmitHidden);
                Console.WriteLine($"HTML saved without hidden rows to: {htmlWithoutHidden}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving HTML without hidden rows: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 2. Export HTML with hidden rows included
            // -------------------------------------------------
            HtmlSaveOptions optionsIncludeHidden = new HtmlSaveOptions
            {
                ExportHiddenWorksheet = true,
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };

            try
            {
                workbook.Save(htmlWithHidden, optionsIncludeHidden);
                Console.WriteLine($"HTML saved with hidden rows to: {htmlWithHidden}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving HTML with hidden rows: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 3. Verify the presence/absence of the hidden row data
            // -------------------------------------------------
            VerifyHiddenRow(htmlWithoutHidden, "Hidden Row", expectPresent: false);
            VerifyHiddenRow(htmlWithHidden, "Hidden Row", expectPresent: true);
        }

        /// <summary>
        /// Reads the generated HTML file and checks whether a specific marker text is present.
        /// </summary>
        /// <param name="htmlPath">Path to the HTML file.</param>
        /// <param name="marker">The unique text placed in the hidden row.</param>
        /// <param name="expectPresent">True if the marker should be present; false otherwise.</param>
        private static void VerifyHiddenRow(string htmlPath, string marker, bool expectPresent)
        {
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Verification failed: File not found - {htmlPath}");
                return;
            }

            string htmlContent;
            try
            {
                htmlContent = File.ReadAllText(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading HTML file '{htmlPath}': {ex.Message}");
                return;
            }

            bool containsMarker = htmlContent.Contains(marker);
            if (containsMarker == expectPresent)
            {
                Console.WriteLine($"Verification passed for '{Path.GetFileName(htmlPath)}': hidden row {(expectPresent ? "present" : "omitted")} as expected.");
            }
            else
            {
                Console.WriteLine($"Verification FAILED for '{Path.GetFileName(htmlPath)}': hidden row {(expectPresent ? "missing" : "unexpectedly present")}.");
            }
        }
    }
}