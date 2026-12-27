using System;
using System.IO;
using Aspose.Cells;

namespace PageSetupCopyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Load an existing workbook or create a new one with two worksheets
                string sourcePath = "source.xlsx";
                Workbook workbook;

                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    workbook = new Workbook();
                    workbook.Worksheets[0].Name = "SourceSheet";
                    int destIdx = workbook.Worksheets.Add();
                    workbook.Worksheets[destIdx].Name = "DestinationSheet";
                }

                // Retrieve source and destination worksheets
                Worksheet sourceSheet = workbook.Worksheets["SourceSheet"];
                Worksheet destSheet = workbook.Worksheets["DestinationSheet"];

                if (sourceSheet == null || destSheet == null)
                {
                    Console.WriteLine("Required worksheets are missing.");
                    return;
                }

                // Ensure the source sheet has a page‑setup configuration
                InitializeSamplePageSetup(sourceSheet.PageSetup);

                // Copy page‑setup settings
                CopyPageSetup(sourceSheet.PageSetup, destSheet.PageSetup);

                // Save the result
                string outputPath = "CopyPageSetupDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"PageSetup copied successfully from '{sourceSheet.Name}' to '{destSheet.Name}'.");
                Console.WriteLine($"Result saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while copying PageSetup:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Copies supported PageSetup properties from source to destination.
        /// </summary>
        private static void CopyPageSetup(PageSetup source, PageSetup dest)
        {
            // Print area and titles
            dest.PrintArea = source.PrintArea;
            dest.PrintTitleRows = source.PrintTitleRows;
            dest.PrintTitleColumns = source.PrintTitleColumns;

            // Orientation and paper size
            dest.Orientation = source.Orientation;
            dest.PaperSize = source.PaperSize;

            // Scaling
            dest.Zoom = source.Zoom;
            dest.FitToPagesTall = source.FitToPagesTall;
            dest.FitToPagesWide = source.FitToPagesWide;

            // Margins (in inches)
            dest.LeftMargin = source.LeftMargin;
            dest.RightMargin = source.RightMargin;
            dest.TopMargin = source.TopMargin;
            dest.BottomMargin = source.BottomMargin;
            dest.HeaderMargin = source.HeaderMargin;
            dest.FooterMargin = source.FooterMargin;

            // Centering
            dest.CenterHorizontally = source.CenterHorizontally;
            dest.CenterVertically = source.CenterVertically;

            // Headers and footers (0 = left, 1 = center, 2 = right)
            dest.SetHeader(0, source.GetHeader(0));
            dest.SetHeader(1, source.GetHeader(1));
            dest.SetHeader(2, source.GetHeader(2));

            dest.SetFooter(0, source.GetFooter(0));
            dest.SetFooter(1, source.GetFooter(1));
            dest.SetFooter(2, source.GetFooter(2));

            // Header/footer pictures (if any) – copy only when source has pictures
            for (int i = 0; i < 3; i++)
            {
                // Aspose.Cells does not expose a GetHeaderPicture method, so we skip copying pictures.
                // If needed, picture bytes must be obtained by other means (e.g., from a file).
                // This loop is kept for future extension.
            }

            // Print options
            dest.PrintGridlines = source.PrintGridlines;
            dest.PrintHeadings = source.PrintHeadings;
            dest.PrintComments = source.PrintComments;
            dest.PrintQuality = source.PrintQuality;
            dest.BlackAndWhite = source.BlackAndWhite;

            // Additional settings (if available)
            dest.FirstPageNumber = source.FirstPageNumber;
            dest.Order = source.Order;
        }

        /// <summary>
        /// Initializes a variety of PageSetup properties for demonstration.
        /// </summary>
        private static void InitializeSamplePageSetup(PageSetup ps)
        {
            ps.PrintArea = "A1:D20";
            ps.PrintTitleRows = "1:2";
            ps.PrintTitleColumns = "A:B";
            ps.Orientation = PageOrientationType.Landscape;
            ps.PaperSize = PaperSizeType.PaperA4;
            ps.Zoom = 90;
            ps.LeftMargin = 0.5;
            ps.RightMargin = 0.5;
            ps.TopMargin = 0.75;
            ps.BottomMargin = 0.75;
            ps.CenterHorizontally = true;
            ps.CenterVertically = false;

            ps.SetHeader(0, "&G"); // left header picture placeholder
            ps.SetHeader(1, "Sample Report");
            ps.SetHeader(2, "&D"); // right header date

            ps.SetFooter(0, "Confidential");
            ps.SetFooter(1, "Page &P of &N");
            ps.SetFooter(2, "&T"); // right footer time

            // Optional header picture
            string logoPath = "logo.png";
            if (File.Exists(logoPath))
            {
                byte[] logoBytes = File.ReadAllBytes(logoPath);
                ps.SetHeaderPicture(0, logoBytes);
            }
        }
    }
}