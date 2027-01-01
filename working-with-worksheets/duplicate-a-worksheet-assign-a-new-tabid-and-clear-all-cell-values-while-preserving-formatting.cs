using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace WorksheetDuplicateAndClear
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a sample workbook
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Creating a sample workbook.");

                    Workbook sample = new Workbook();
                    Worksheet ws = sample.Worksheets[0];
                    ws.Name = "SourceSheet";

                    // Populate some sample data with formatting
                    ws.Cells["A1"].PutValue("Header1");
                    ws.Cells["B1"].PutValue("Header2");
                    ws.Cells["A2"].PutValue(123);
                    ws.Cells["B2"].PutValue(456.78);
                    ws.Cells["A3"].PutValue("Text");
                    ws.Cells["B3"].PutValue(DateTime.Now);

                    // Apply simple formatting
                    Style headerStyle = sample.CreateStyle();
                    headerStyle.Font.IsBold = true;
                    headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                    headerStyle.Pattern = BackgroundType.Solid;
                    ws.Cells["A1:B1"].SetStyle(headerStyle);

                    sample.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection worksheets = workbook.Worksheets;

                // Choose the worksheet to duplicate (first worksheet)
                int sourceIndex = 0;
                Worksheet sourceSheet = worksheets[sourceIndex];
                Console.WriteLine($"Duplicating worksheet '{sourceSheet.Name}' (TabId={sourceSheet.TabId}).");

                // Duplicate the worksheet
                int duplicatedIndex = worksheets.AddCopy(sourceIndex);
                Worksheet duplicatedSheet = worksheets[duplicatedIndex];
                Console.WriteLine($"Duplicated worksheet created at index {duplicatedIndex} with name '{duplicatedSheet.Name}'.");

                // Assign a new TabId (ensure it does not clash with existing ones)
                int maxTabId = worksheets.Max(ws => ws.TabId);
                duplicatedSheet.TabId = maxTabId + 1;
                Console.WriteLine($"Assigned new TabId {duplicatedSheet.TabId} to duplicated worksheet.");

                // Optionally rename the duplicated sheet to avoid name clash
                string baseName = sourceSheet.Name + "_Copy";
                string newName = baseName;
                int suffix = 1;
                while (worksheets.Any(ws => ws.Name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                {
                    newName = $"{baseName}{suffix}";
                    suffix++;
                }
                duplicatedSheet.Name = newName;
                Console.WriteLine($"Renamed duplicated worksheet to '{newName}'.");

                // Clear all cell values while preserving formatting
                // Determine the used range and clear its contents
                int maxRow = duplicatedSheet.Cells.MaxDataRow;
                int maxCol = duplicatedSheet.Cells.MaxDataColumn;
                if (maxRow >= 0 && maxCol >= 0)
                {
                    duplicatedSheet.Cells.ClearContents(0, 0, maxRow + 1, maxCol + 1);
                }
                Console.WriteLine("Cleared all cell values from the duplicated worksheet, formatting preserved.");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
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