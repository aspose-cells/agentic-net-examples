using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace TimelineUpdateAndPdfRender
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPdfPath = "updated_timeline.pdf";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

                // -------------------------------------------------
                // 1. Locate or create a chart (timeline representation)
                // -------------------------------------------------
                Chart chart = null;
                if (sheet.Charts.Count > 0)
                {
                    // Use the first existing chart
                    chart = sheet.Charts[0];
                    Console.WriteLine("Existing chart found and will be updated.");
                }
                else
                {
                    // No chart exists – create a simple column chart as a placeholder for the timeline
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    chart = sheet.Charts[chartIndex];
                    Console.WriteLine("No existing chart found. A new chart has been created.");
                }

                // -------------------------------------------------
                // 2. Add a new data series to the chart
                // -------------------------------------------------
                // Assume the workbook already contains data in columns A and B.
                // We'll add a new series based on column C (C2:C5). Adjust range as needed.
                string newSeriesRange = "C2:C5";
                try
                {
                    // The second parameter (true) indicates that the series uses the same category (X) axis as existing series.
                    chart.NSeries.Add(newSeriesRange, true);
                    Console.WriteLine($"New data series added from range {newSeriesRange}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add new series: {ex.Message}");
                }

                // -------------------------------------------------
                // 3. Add an annotation (comment) to a cell to describe the update
                // -------------------------------------------------
                string annotationCell = "A1";
                string annotationText = "Timeline updated: new series added from " + newSeriesRange;
                try
                {
                    // Add a comment if it does not already exist
                    int commentIndex = sheet.Comments.Add(annotationCell);
                    Comment comment = sheet.Comments[commentIndex];
                    comment.Note = annotationText; // plain text note
                    Console.WriteLine($"Annotation comment added to cell {annotationCell}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add annotation comment: {ex.Message}");
                }

                // -------------------------------------------------
                // 4. Prepare PDF save options (including any desired security or compliance)
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                    // Uncomment the following lines to add password protection
                    // SecurityOptions = new PdfSecurityOptions
                    // {
                    //     UserPassword = "user",
                    //     OwnerPassword = "owner",
                    //     Permissions = PdfPermissions.Print | PdfPermissions.Modify
                    // }
                };

                // -------------------------------------------------
                // 5. Save the workbook as PDF
                // -------------------------------------------------
                try
                {
                    // Use the overload that accepts SaveOptions
                    workbook.Save(outputPdfPath, pdfOptions);
                    Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdfPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}