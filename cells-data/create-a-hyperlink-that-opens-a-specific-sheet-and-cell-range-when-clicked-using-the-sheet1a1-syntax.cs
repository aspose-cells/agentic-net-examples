using System;
using System.IO;
using Aspose.Cells;

namespace HyperlinkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "HyperlinkToSheetRange.xlsx";

            try
            {
                // 1. Create a new workbook with a default worksheet (Sheet1)
                Workbook workbook = new Workbook();

                // 2. Access the default worksheet (Sheet1)
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                // 3. Add some sample data to Sheet1 (optional, just for visual reference)
                sheet1.Cells["A1"].PutValue("Click the link below:");
                sheet1.Cells["B2"].PutValue("Go to Sheet2!C3");

                // 4. Add a second worksheet (Sheet2) and put data in the target cell (C3)
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";
                sheet2.Cells["C3"].PutValue("You have arrived!");

                // 5. Create an internal hyperlink on Sheet1!B2 that points to Sheet2!C3
                //    The address format for an internal link is "#SheetName!CellReference"
                string internalAddress = "#Sheet2!C3";

                //    Add the hyperlink. Parameters: firstRow, firstColumn, firstRowOfRange, firstColumnOfRange, address
                //    Here we link the single cell B2 (row 1, column 1) to the address.
                sheet1.Hyperlinks.Add(1, 1, 1, 1, internalAddress);

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // 7. Load the workbook back to verify the hyperlink (ensure the file exists)
                if (File.Exists(outputPath))
                {
                    Workbook loadedWorkbook = new Workbook(outputPath);
                    Worksheet loadedSheet1 = loadedWorkbook.Worksheets["Sheet1"];
                    Hyperlink hyperlink = loadedSheet1.Hyperlinks[0];

                    Console.WriteLine("Hyperlink verification:");
                    Console.WriteLine($"  Address: {hyperlink.Address}");
                    Console.WriteLine($"  Text to Display: {hyperlink.TextToDisplay}");

                    // 8. Demonstrate navigation by parsing the address
                    if (!string.IsNullOrEmpty(hyperlink.Address) && hyperlink.Address.StartsWith("#"))
                    {
                        // Remove leading '#'
                        string target = hyperlink.Address.Substring(1);
                        // Split into sheet name and cell reference
                        string[] parts = target.Split('!');
                        if (parts.Length == 2)
                        {
                            string targetSheetName = parts[0];
                            string targetCellRef = parts[1];
                            Worksheet targetSheet = loadedWorkbook.Worksheets[targetSheetName];
                            Cell targetCell = targetSheet.Cells[targetCellRef];
                            Console.WriteLine($"  Target Sheet: {targetSheetName}");
                            Console.WriteLine($"  Target Cell: {targetCellRef} = {targetCell.Value}");
                        }
                    }
                }
                else
                {
                    Console.WriteLine($"Error: The file '{outputPath}' was not found after saving.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the hyperlink workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}