using System;
using Aspose.Cells;
using System.IO;

namespace WorksheetPageSetupCopyCompare
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------
                // 1. Create source workbook and configure page setup
                // -----------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Set some sample data
                sourceSheet.Cells["A1"].PutValue("Sample Data");
                sourceSheet.Cells["B2"].PutValue(12345);

                // Configure page setup
                PageSetup srcSetup = sourceSheet.PageSetup;
                srcSetup.PaperSize = PaperSizeType.PaperA4;
                srcSetup.Orientation = PageOrientationType.Landscape;
                srcSetup.LeftMargin = 0.5;   // centimeters
                srcSetup.RightMargin = 0.5;
                srcSetup.TopMargin = 0.7;
                srcSetup.BottomMargin = 0.7;

                // Optional: save source workbook for inspection
                string sourcePath = "SourceWorkbook.xlsx";
                sourceWorkbook.Save(sourcePath);
                Console.WriteLine($"Source workbook saved as '{sourcePath}'.");

                // -----------------------------
                // 2. Copy worksheet to a new workbook
                // -----------------------------
                Workbook destWorkbook = new Workbook();
                // Remove the default empty sheet created by the constructor
                destWorkbook.Worksheets.Clear();

                // Add a copy of the source worksheet (AddCopy expects the sheet name)
                int copiedIndex = destWorkbook.Worksheets.AddCopy(sourceSheet.Name);
                Worksheet destSheet = destWorkbook.Worksheets[copiedIndex];
                destSheet.Name = "CopiedSheet";

                // -----------------------------
                // 3. Compare page setup properties
                // -----------------------------
                PageSetup destSetup = destSheet.PageSetup;

                bool paperSizeMatch = srcSetup.PaperSize == destSetup.PaperSize;
                bool orientationMatch = srcSetup.Orientation == destSetup.Orientation;
                bool leftMarginMatch = Math.Abs(srcSetup.LeftMargin - destSetup.LeftMargin) < 0.0001;
                bool rightMarginMatch = Math.Abs(srcSetup.RightMargin - destSetup.RightMargin) < 0.0001;
                bool topMarginMatch = Math.Abs(srcSetup.TopMargin - destSetup.TopMargin) < 0.0001;
                bool bottomMarginMatch = Math.Abs(srcSetup.BottomMargin - destSetup.BottomMargin) < 0.0001;

                Console.WriteLine("=== Page Setup Comparison Results ===");
                Console.WriteLine($"Paper Size Match      : {paperSizeMatch} (Source: {srcSetup.PaperSize}, Destination: {destSetup.PaperSize})");
                Console.WriteLine($"Orientation Match     : {orientationMatch} (Source: {srcSetup.Orientation}, Destination: {destSetup.Orientation})");
                Console.WriteLine($"Left Margin Match     : {leftMarginMatch} (Source: {srcSetup.LeftMargin}, Destination: {destSetup.LeftMargin})");
                Console.WriteLine($"Right Margin Match    : {rightMarginMatch} (Source: {srcSetup.RightMargin}, Destination: {destSetup.RightMargin})");
                Console.WriteLine($"Top Margin Match      : {topMarginMatch} (Source: {srcSetup.TopMargin}, Destination: {destSetup.TopMargin})");
                Console.WriteLine($"Bottom Margin Match   : {bottomMarginMatch} (Source: {srcSetup.BottomMargin}, Destination: {destSetup.BottomMargin})");

                if (paperSizeMatch && orientationMatch && leftMarginMatch && rightMarginMatch && topMarginMatch && bottomMarginMatch)
                {
                    Console.WriteLine("All page setup properties match exactly after copying.");
                }
                else
                {
                    Console.WriteLine("One or more page setup properties do NOT match after copying.");
                }

                // -----------------------------
                // 4. Save the destination workbook
                // -----------------------------
                string destPath = "DestinationWorkbook.xlsx";
                destWorkbook.Save(destPath);
                Console.WriteLine($"Destination workbook saved as '{destPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}