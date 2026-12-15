// Title: How to set a custom maximum row height after AutoFitRow in Aspose.Cells for .NET (C#)
// Common Searches: asp.net how to cap row height after using AutoFitRow in Aspose.Cells | c# limit Excel row height to 30 points with Aspose.Cells | prevent rows from expanding too tall when wrapping text in Aspose.Cells workbook | apply a maximum row height constraint after AutoFitRow in .NET | set row height ceiling programmatically with Aspose.Cells C#
// Tags: auto‑fit row with height ceiling Aspose.Cells | c# limit row height Aspose.Cells | wrap text row height cap .NET | excel row height restriction using Aspose.Cells | enforce row height ceiling post AutoFitRow

using System;
using Aspose.Cells;

namespace AsposeCellsRowHeightLimitDemo
{
    // The example creates a workbook, writes long wrapped text into cells A1‑A3, defines a 30‑point maximum row height, auto‑fits rows 0‑2, then iterates over those rows to reset any height that exceeds the limit before saving the file as RowHeightLimited.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate cells with long text that would normally cause a very tall row
                worksheet.Cells["A1"].PutValue("This is a very long piece of text that will wrap and cause the row to become extremely tall when AutoFitRow is applied.");
                worksheet.Cells["A2"].PutValue("Another long text entry that should also wrap across multiple lines, potentially exceeding a reasonable row height.");
                worksheet.Cells["A3"].PutValue("Short text");

                // Enable text wrapping for the cells that contain long text
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;
                worksheet.Cells["A1"].SetStyle(wrapStyle);
                worksheet.Cells["A2"].SetStyle(wrapStyle);

                // Define a custom maximum row height (in points). 30 points ≈ 40 pixels.
                const double maxRowHeight = 30.0;

                // Auto‑fit the rows that contain data
                // Here we autofit rows 0 through 2 (A1:A3)
                worksheet.AutoFitRow(0, 2, 0, 0);

                // Enforce the maximum row height after autofitting
                RowCollection rows = worksheet.Cells.Rows;
                for (int i = 0; i <= 2; i++)
                {
                    if (rows[i].Height > maxRowHeight)
                    {
                        rows[i].Height = maxRowHeight;
                    }
                }

                // Save the result
                string outputPath = "RowHeightLimited.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Rows have been auto‑fitted with a maximum height of " + maxRowHeight + " points.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
