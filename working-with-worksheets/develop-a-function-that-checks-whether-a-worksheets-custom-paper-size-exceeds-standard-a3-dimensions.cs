using System;
using System.IO;
using Aspose.Cells;

namespace CustomPaperSizeChecker
{
    class Program
    {
        // Standard A3 dimensions in inches (1 inch = 25.4 mm)
        private const double A3WidthInInches  = 11.69; // 297 mm
        private const double A3HeightInInches = 16.54; // 420 mm

        /// <summary>
        /// Determines whether the worksheet uses a custom paper size that is larger than the standard A3 size.
        /// </summary>
        /// <param name="worksheet">The worksheet to examine.</param>
        /// <returns>True if the custom paper size exceeds A3 dimensions; otherwise false.</returns>
        static bool IsCustomPaperSizeLargerThanA3(Worksheet worksheet)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));

            PageSetup setup = worksheet.PageSetup;

            // Retrieve the current paper dimensions (in inches).
            double width  = setup.PaperWidth;
            double height = setup.PaperHeight;

            // Take orientation into account – compare the larger side with A3 height.
            double largerSide = Math.Max(width, height);
            double smallerSide = Math.Min(width, height);

            // A3 dimensions: larger side = 16.54", smaller side = 11.69"
            return largerSide > A3HeightInInches || smallerSide > A3WidthInInches;
        }

        static void Main(string[] args)
        {
            try
            {
                string workbookPath;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                }
                else
                {
                    // No valid input file supplied – create a temporary workbook for demonstration.
                    workbookPath = "DemoCustomPaperSize.xlsx";
                    Workbook demoWb = new Workbook();
                    Worksheet demoWs = demoWb.Worksheets[0];
                    demoWs.Name = "DemoSheet";

                    // Set a standard paper size (custom sizes cannot be set directly in newer API versions).
                    demoWs.PageSetup.PaperSize = PaperSizeType.PaperA4;

                    // Save the demo workbook.
                    demoWb.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created demo workbook \"{workbookPath}\" with a standard paper size.");
                }

                // Ensure the workbook file exists before loading.
                if (!File.Exists(workbookPath))
                {
                    Console.Error.WriteLine($"Workbook file not found: {workbookPath}");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);
                Worksheet ws = workbook.Worksheets[0]; // Examine the first worksheet.

                bool exceedsA3 = IsCustomPaperSizeLargerThanA3(ws);

                Console.WriteLine($"Worksheet \"{ws.Name}\" custom paper size exceeds A3: {exceedsA3}");
                Console.WriteLine($"PaperSize   : {ws.PageSetup.PaperSize}");
                Console.WriteLine($"PaperWidth  : {ws.PageSetup.PaperWidth:F2} inches");
                Console.WriteLine($"PaperHeight : {ws.PageSetup.PaperHeight:F2} inches");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while checking the custom paper size:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}