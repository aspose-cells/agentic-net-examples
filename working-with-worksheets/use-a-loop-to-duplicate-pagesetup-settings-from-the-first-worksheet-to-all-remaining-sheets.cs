using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook. Change as needed.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook = null;

        // Load existing workbook or create a new one with sample data if the file does not exist.
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
            workbook = new Workbook();
            // Create a few worksheets for demonstration.
            workbook.Worksheets.Add("Sheet2");
            workbook.Worksheets.Add("Sheet3");

            // Set up some page‑setup properties on the first sheet.
            Worksheet firstSheet = workbook.Worksheets[0];
            firstSheet.Name = "TemplateSheet";
            firstSheet.PageSetup.PrintArea = "A1:D20";
            firstSheet.PageSetup.PrintTitleRows = "1:2";
            firstSheet.PageSetup.PrintTitleColumns = "A:B";
            firstSheet.PageSetup.Orientation = PageOrientationType.Landscape;
            firstSheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
            firstSheet.PageSetup.Zoom = 90;
            firstSheet.PageSetup.LeftMargin = 0.5;
            firstSheet.PageSetup.RightMargin = 0.5;
            firstSheet.PageSetup.TopMargin = 0.75;
            firstSheet.PageSetup.BottomMargin = 0.75;
            firstSheet.PageSetup.CenterHorizontally = true;
            firstSheet.PageSetup.CenterVertically = false;

            // Add some sample data.
            firstSheet.Cells["A1"].PutValue("Header");
            for (int i = 2; i <= 20; i++)
            {
                firstSheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                firstSheet.Cells[$"B{i}"].PutValue(i * 10);
            }

            // Save the sample workbook so the user can see the source file.
            try
            {
                workbook.Save(inputPath);
                Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                return;
            }
        }

        // Ensure there is at least one worksheet.
        if (workbook.Worksheets.Count == 0)
        {
            Console.WriteLine("The workbook contains no worksheets.");
            return;
        }

        // Get the PageSetup from the first worksheet.
        Worksheet sourceWorksheet = workbook.Worksheets[0];
        PageSetup sourceSetup = sourceWorksheet.PageSetup;

        // Loop through all remaining worksheets and copy the page‑setup settings.
        for (int i = 1; i < workbook.Worksheets.Count; i++)
        {
            Worksheet targetWorksheet = workbook.Worksheets[i];
            PageSetup targetSetup = targetWorksheet.PageSetup;

            try
            {
                // Copy individual properties. Add more properties here if needed.
                targetSetup.PrintArea = sourceSetup.PrintArea;
                targetSetup.PrintTitleRows = sourceSetup.PrintTitleRows;
                targetSetup.PrintTitleColumns = sourceSetup.PrintTitleColumns;
                targetSetup.Orientation = sourceSetup.Orientation;
                targetSetup.PaperSize = sourceSetup.PaperSize;
                targetSetup.Zoom = sourceSetup.Zoom;
                targetSetup.LeftMargin = sourceSetup.LeftMargin;
                targetSetup.RightMargin = sourceSetup.RightMargin;
                targetSetup.TopMargin = sourceSetup.TopMargin;
                targetSetup.BottomMargin = sourceSetup.BottomMargin;
                targetSetup.CenterHorizontally = sourceSetup.CenterHorizontally;
                targetSetup.CenterVertically = sourceSetup.CenterVertically;
                targetSetup.FitToPagesWide = sourceSetup.FitToPagesWide;
                targetSetup.FitToPagesTall = sourceSetup.FitToPagesTall;
                targetSetup.HeaderMargin = sourceSetup.HeaderMargin;
                targetSetup.FooterMargin = sourceSetup.FooterMargin;

                // Copy header/footer text if they are set.
                // Header and footer are accessed via SetHeader/SetFooter methods; we can retrieve the raw strings using GetHeader/GetFooter.
                // Since GetHeader/GetFooter are not exposed directly, we copy only the simple text parts using SetHeader/SetFooter with the same index.
                // Index 0 = left, 1 = center, 2 = right.
                for (int section = 0; section <= 2; section++)
                {
                    // Left, Center, Right header
                    string header = sourceSetup.GetHeader(section);
                    if (!string.IsNullOrEmpty(header))
                        targetSetup.SetHeader(section, header);

                    // Left, Center, Right footer
                    string footer = sourceSetup.GetFooter(section);
                    if (!string.IsNullOrEmpty(footer))
                        targetSetup.SetFooter(section, footer);
                }

                Console.WriteLine($"Copied page‑setup from sheet \"{sourceWorksheet.Name}\" to sheet \"{targetWorksheet.Name}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to copy page‑setup to sheet \"{targetWorksheet.Name}\": {ex.Message}");
            }
        }

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook with duplicated page‑setup saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook \"{outputPath}\": {ex.Message}");
        }
    }
}