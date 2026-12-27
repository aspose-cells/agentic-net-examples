using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSearchDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate non‑contiguous ranges G1:G10 and H1:H10 with sample data
                for (int i = 0; i < 10; i++)
                {
                    // G column values: "Item0", "Item1", ..., "Item9"
                    cells[$"G{i + 1}"].PutValue($"Item{i}");

                    // H column values: "Target" appears at H5, others are generic
                    if (i == 4) // H5 (zero‑based index 4) will contain the search target
                        cells[$"H{i + 1}"].PutValue("Target");
                    else
                        cells[$"H{i + 1}"].PutValue($"Data{i}");
                }

                // Create FindOptions and limit the search to the two ranges.
                // Aspose.Cells FindOptions.SetRange expects a CellArea, so we create one that
                // covers G1:H10 (the smallest contiguous area that includes both ranges).
                FindOptions findOptions = new FindOptions();
                CellArea searchArea = CellArea.CreateCellArea(0, 6, 9, 7); // Rows 0‑9, Columns G(6)‑H(7)
                findOptions.SetRange(searchArea);

                // Perform the search for the text "Target"
                Cell foundCell = cells.Find("Target", null, findOptions);

                if (foundCell != null)
                    Console.WriteLine($"Found \"Target\" at address: {foundCell.Name}");
                else
                    Console.WriteLine("The value \"Target\" was not found within the specified ranges.");

                // Save the workbook to verify the data (optional)
                string outputPath = "SearchLimitedToNonContiguousRanges.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                    Directory.CreateDirectory(outputDir);

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}