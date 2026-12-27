using System;
using System.IO;
using Aspose.Cells;

namespace ExportNamedRanges
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be passed via command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "WorkbookWithSummary.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a sample one if the file does not exist
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Ensure a summary worksheet exists (create if necessary)
                const string summarySheetName = "Summary";
                Worksheet summarySheet = GetOrCreateSummaryWorksheet(workbook, summarySheetName);

                // Write header row
                Cells cells = summarySheet.Cells;
                cells["A1"].PutValue("Named Range");
                cells["B1"].PutValue("Refers To");
                cells["C1"].PutValue("Is Formula");

                // Style the header (bold)
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                StyleFlag flag = new StyleFlag { FontBold = true };
                cells["A1"].SetStyle(headerStyle, flag);
                cells["B1"].SetStyle(headerStyle, flag);
                cells["C1"].SetStyle(headerStyle, flag);

                // Iterate over all named ranges in the workbook
                int rowIndex = 1; // zero‑based; row 1 is the second row (after header)
                foreach (Name namedRange in workbook.Worksheets.Names)
                {
                    // Aspose.Cells does not expose a built‑in flag; include all user‑defined names
                    string nameText = namedRange.Text;          // The name itself
                    string refersTo = namedRange.RefersTo;      // The address or formula string
                    bool isFormula = !string.IsNullOrEmpty(refersTo) && refersTo.StartsWith("=");

                    // Populate cells
                    cells[rowIndex, 0].PutValue(nameText);
                    cells[rowIndex, 1].PutValue(refersTo);
                    cells[rowIndex, 2].PutValue(isFormula ? "Yes" : "No");

                    rowIndex++;
                }

                // Auto‑fit columns for better readability
                summarySheet.AutoFitColumns();

                // Save the workbook with the new summary sheet
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Summary worksheet created and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Retrieves an existing worksheet named <paramref name="sheetName"/> or creates a new one.
        /// </summary>
        private static Worksheet GetOrCreateSummaryWorksheet(Workbook workbook, string sheetName)
        {
            // Try to find an existing sheet with the requested name
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (string.Equals(ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // Clear previous content
                    ws.Cells.Clear();
                    return ws;
                }
            }

            // Not found – add a new worksheet
            int index = workbook.Worksheets.Add();
            Worksheet newSheet = workbook.Worksheets[index];
            newSheet.Name = sheetName;
            return newSheet;
        }

        /// <summary>
        /// Creates a sample workbook containing a few named ranges for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Populate some data
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["A2"].PutValue("Apples");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("Bananas");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("Cherries");
            ws.Cells["B4"].PutValue(15);

            // Define named ranges
            // Simple range
            int idx1 = wb.Worksheets.Names.Add("ItemRange");
            Name name1 = wb.Worksheets.Names[idx1];
            name1.RefersTo = "=Data!$A$2:$A$4";

            // Range that is a formula (sum of quantities)
            int idx2 = wb.Worksheets.Names.Add("TotalQuantity");
            Name name2 = wb.Worksheets.Names[idx2];
            name2.RefersTo = "=SUM(Data!$B$2:$B$4)";

            // Single cell named range
            int idx3 = wb.Worksheets.Names.Add("Header");
            Name name3 = wb.Worksheets.Names[idx3];
            name3.RefersTo = "=Data!$A$1";

            return wb;
        }
    }
}