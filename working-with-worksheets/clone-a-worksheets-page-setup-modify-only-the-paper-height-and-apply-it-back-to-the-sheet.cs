using System;
using Aspose.Cells;

namespace WorksheetPageSetupCloneDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SourceSheet";

                // Set some initial page‑setup properties on the source sheet
                PageSetup srcSetup = sheet.PageSetup;
                srcSetup.PrintArea = "A1:D20";
                srcSetup.PrintTitleRows = "1:2";
                srcSetup.Orientation = PageOrientationType.Portrait;
                srcSetup.PaperSize = PaperSizeType.PaperA4;
                srcSetup.LeftMargin = 0.5;
                srcSetup.RightMargin = 0.5;
                srcSetup.TopMargin = 0.75;
                srcSetup.BottomMargin = 0.75;
                srcSetup.Zoom = 100;

                // Clone the page setup
                PageSetup clonedSetup = ClonePageSetup(srcSetup, workbook);

                // Modify only the paper size in the cloned setup (e.g., change to Letter)
                clonedSetup.PaperSize = PaperSizeType.PaperLetter;

                // Apply the modified cloned setup back to the worksheet
                ApplyPageSetup(clonedSetup, sheet.PageSetup);

                // Save the workbook to verify the changes
                string outFile = "ClonedPageSetupDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outFile}'. Paper size has been changed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a copy of a PageSetup object using a temporary worksheet.
        /// </summary>
        /// <param name="source">The source PageSetup to clone.</param>
        /// <param name="workbook">The workbook used to host the temporary worksheet.</param>
        /// <returns>A PageSetup instance with copied values.</returns>
        private static PageSetup ClonePageSetup(PageSetup source, Workbook workbook)
        {
            // Add a temporary worksheet to obtain a PageSetup instance
            int tempIndex = workbook.Worksheets.Add();
            Worksheet tempSheet = workbook.Worksheets[tempIndex];
            PageSetup clone = tempSheet.PageSetup;

            // Copy relevant properties
            clone.PrintArea = source.PrintArea;
            clone.PrintTitleRows = source.PrintTitleRows;
            clone.PrintTitleColumns = source.PrintTitleColumns;
            clone.Orientation = source.Orientation;
            clone.PaperSize = source.PaperSize;
            clone.LeftMargin = source.LeftMargin;
            clone.RightMargin = source.RightMargin;
            clone.TopMargin = source.TopMargin;
            clone.BottomMargin = source.BottomMargin;
            clone.HeaderMargin = source.HeaderMargin;
            clone.FooterMargin = source.FooterMargin;
            clone.Zoom = source.Zoom;
            clone.FitToPagesWide = source.FitToPagesWide;
            clone.FitToPagesTall = source.FitToPagesTall;
            clone.CenterHorizontally = source.CenterHorizontally;
            clone.CenterVertically = source.CenterVertically;
            clone.PrintGridlines = source.PrintGridlines;
            clone.PrintHeadings = source.PrintHeadings;
            clone.BlackAndWhite = source.BlackAndWhite;
            clone.FirstPageNumber = source.FirstPageNumber;
            clone.Order = source.Order;
            clone.PrintComments = source.PrintComments;
            clone.PrintErrors = source.PrintErrors;
            clone.PrintQuality = source.PrintQuality;

            // Remove the temporary worksheet; the cloned PageSetup remains usable
            workbook.Worksheets.RemoveAt(tempIndex);

            return clone;
        }

        /// <summary>
        /// Copies all supported properties from a source PageSetup to a target PageSetup.
        /// </summary>
        /// <param name="source">The source PageSetup containing the desired values.</param>
        /// <param name="target">The target PageSetup to receive the values.</param>
        private static void ApplyPageSetup(PageSetup source, PageSetup target)
        {
            target.PrintArea = source.PrintArea;
            target.PrintTitleRows = source.PrintTitleRows;
            target.PrintTitleColumns = source.PrintTitleColumns;
            target.Orientation = source.Orientation;
            target.PaperSize = source.PaperSize;
            target.LeftMargin = source.LeftMargin;
            target.RightMargin = source.RightMargin;
            target.TopMargin = source.TopMargin;
            target.BottomMargin = source.BottomMargin;
            target.HeaderMargin = source.HeaderMargin;
            target.FooterMargin = source.FooterMargin;
            target.Zoom = source.Zoom;
            target.FitToPagesWide = source.FitToPagesWide;
            target.FitToPagesTall = source.FitToPagesTall;
            target.CenterHorizontally = source.CenterHorizontally;
            target.CenterVertically = source.CenterVertically;
            target.PrintGridlines = source.PrintGridlines;
            target.PrintHeadings = source.PrintHeadings;
            target.BlackAndWhite = source.BlackAndWhite;
            target.FirstPageNumber = source.FirstPageNumber;
            target.Order = source.Order;
            target.PrintComments = source.PrintComments;
            target.PrintErrors = source.PrintErrors;
            target.PrintQuality = source.PrintQuality;
        }
    }
}