using System;
using System.IO;
using Aspose.Cells;

namespace ClonePageSetupDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the template and the result workbook.
            string templatePath = "Template.xlsx";
            string resultPath = "ClonedPageSetup.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1 – Ensure a template workbook exists.
                // If the file does not exist we create a simple one with
                // a few page‑setup settings so the demo can run anywhere.
                // ------------------------------------------------------------
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file \"{templatePath}\" not found. Creating a default template...");

                    Workbook templateWb = new Workbook();
                    Worksheet tmplWs = templateWb.Worksheets[0];
                    tmplWs.Name = "TemplateSheet";

                    // Set some page‑setup properties on the template sheet.
                    PageSetup tmplSetup = tmplWs.PageSetup;
                    tmplSetup.PrintArea = "A1:D20";
                    tmplSetup.PrintTitleRows = "1:2";
                    tmplSetup.PrintTitleColumns = "A:B";
                    tmplSetup.Orientation = PageOrientationType.Landscape;
                    tmplSetup.PaperSize = PaperSizeType.PaperA4;
                    tmplSetup.Zoom = 85;
                    tmplSetup.LeftMargin = 0.5;
                    tmplSetup.RightMargin = 0.5;
                    tmplSetup.TopMargin = 0.75;
                    tmplSetup.BottomMargin = 0.75;
                    tmplSetup.SetHeader(0, "&G"); // placeholder for picture
                    tmplSetup.SetHeader(1, "Cloned PageSetup Demo");
                    tmplSetup.SetHeader(2, "&D");
                    tmplSetup.SetFooter(0, "Page &P of &N");

                    // Add a few cells so the template is not empty.
                    tmplWs.Cells["A1"].PutValue("Template Header");
                    tmplWs.Cells["A2"].PutValue("Data 1");
                    tmplWs.Cells["B2"].PutValue(123);
                    tmplWs.Cells["A3"].PutValue("Data 2");
                    tmplWs.Cells["B3"].PutValue(456);

                    templateWb.Save(templatePath);
                    Console.WriteLine($"Default template saved as \"{templatePath}\".");
                }

                // ------------------------------------------------------------
                // Step 2 – Load the template workbook.
                // ------------------------------------------------------------
                Workbook templateWorkbook = new Workbook(templatePath);
                Worksheet templateSheet = templateWorkbook.Worksheets[0]; // first sheet as template

                // ------------------------------------------------------------
                // Step 3 – Create a new workbook and add a fresh worksheet.
                // ------------------------------------------------------------
                Workbook newWorkbook = new Workbook(); // contains one default sheet
                // Add a new sheet (the default sheet will be kept as a placeholder)
                int newSheetIndex = newWorkbook.Worksheets.Add();
                Worksheet newSheet = newWorkbook.Worksheets[newSheetIndex];
                newSheet.Name = "ClonedSheet";

                // ------------------------------------------------------------
                // Step 4 – Clone the PageSetup from the template sheet.
                // ------------------------------------------------------------
                PageSetup srcSetup = templateSheet.PageSetup;
                PageSetup dstSetup = newSheet.PageSetup;

                // Direct property copies
                dstSetup.PrintArea = srcSetup.PrintArea;
                dstSetup.PrintTitleRows = srcSetup.PrintTitleRows;
                dstSetup.PrintTitleColumns = srcSetup.PrintTitleColumns;
                dstSetup.Orientation = srcSetup.Orientation;
                dstSetup.PaperSize = srcSetup.PaperSize;
                dstSetup.Zoom = srcSetup.Zoom;
                dstSetup.LeftMargin = srcSetup.LeftMargin;
                dstSetup.RightMargin = srcSetup.RightMargin;
                dstSetup.TopMargin = srcSetup.TopMargin;
                dstSetup.BottomMargin = srcSetup.BottomMargin;

                // Header and Footer (three sections: left, center, right)
                for (int i = 0; i < 3; i++)
                {
                    // Header
                    string headerText = srcSetup.GetHeader(i);
                    if (!string.IsNullOrEmpty(headerText))
                    {
                        dstSetup.SetHeader(i, headerText);
                    }

                    // Footer
                    string footerText = srcSetup.GetFooter(i);
                    if (!string.IsNullOrEmpty(footerText))
                    {
                        dstSetup.SetFooter(i, footerText);
                    }
                }

                // ------------------------------------------------------------
                // Step 5 – Add some sample data to the new sheet (optional).
                // ------------------------------------------------------------
                newSheet.Cells["A1"].PutValue("This sheet uses the cloned page setup.");
                newSheet.Cells["A2"].PutValue("Check print preview to see margins, orientation, etc.");

                // ------------------------------------------------------------
                // Step 6 – Save the result workbook.
                // ------------------------------------------------------------
                newWorkbook.Save(resultPath);
                Console.WriteLine($"Workbook with cloned page setup saved as \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while cloning the page setup:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}