using System;
using Aspose.Cells;

namespace AsposeCellsPageBreakDemo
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
                sheet.Name = "Demo";

                // Populate the worksheet with sample data (30 rows, 5 columns)
                for (int row = 0; row < 30; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Freeze the top 5 rows (rows 0‑4). 
                // Parameters: row index where the freeze line is placed, column index, number of frozen rows, number of frozen columns.
                sheet.FreezePanes(5, 0, 5, 0); // Freeze first 5 rows, no column freeze

                Console.WriteLine("Frozen rows: 0‑4");

                // Insert manual horizontal page breaks *below* the frozen rows.
                // Adding a break at row 10 means the break occurs *above* row 11 in the printed view.
                int[] breakRows = { 10, 20, 30 };
                foreach (int breakRow in breakRows)
                {
                    sheet.HorizontalPageBreaks.Add(breakRow);
                    Console.WriteLine($"Added horizontal page break at row index {breakRow}");
                }

                // Verification: ensure that all manual page breaks are positioned after the frozen rows.
                HorizontalPageBreakCollection hBreaks = sheet.HorizontalPageBreaks;
                bool allRespectFreeze = true;
                for (int i = 0; i < hBreaks.Count; i++)
                {
                    HorizontalPageBreak hp = hBreaks[i];
                    int breakRow = hp.Row; // Row where the break is placed (0‑based)
                    Console.WriteLine($"Page break {i}: Row = {breakRow}");

                    if (breakRow <= 4) // frozen rows are 0‑4
                    {
                        allRespectFreeze = false;
                        Console.WriteLine($"Warning: Page break at row {breakRow} is within the frozen area!");
                    }
                }

                if (allRespectFreeze)
                {
                    Console.WriteLine("All manual page breaks are below the frozen rows and respect the frozen view.");
                }
                else
                {
                    Console.WriteLine("One or more page breaks violate the frozen rows constraint.");
                }

                // Optional: set the view to Page Layout so that page breaks are visible when the file is opened.
                sheet.ViewType = ViewType.PageLayoutView;

                // Save the workbook
                string outFile = "PageBreaksWithFreeze.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outFile}'. Open it in Excel to see the frozen rows and page breaks.");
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