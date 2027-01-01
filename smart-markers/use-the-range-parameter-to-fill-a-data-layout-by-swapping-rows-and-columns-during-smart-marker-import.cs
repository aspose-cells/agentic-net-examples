// Title: Transpose rows and columns during smart marker import using the Range parameter and SwapRowsAndColumns option in Aspose.Cells (C#)
// Common Searches: Aspose.Cells C# smart marker transpose rows to columns using Range parameter | C# example of using ?SwapRowsAndColumns with WorkbookDesigner | Import DataTable into Excel template and swap rows and columns with smart markers | How to apply Range syntax and SwapRowsAndColumns option in Aspose.Cells smart markers | Transpose data during smart marker processing in Aspose.Cells C#
// Tags: smart marker range swaprowsandcolumns | WorkbookDesigner transposed import | Aspose.Cells C# DataTable to Excel transpose | Excel template smart marker transposition | range parameter smart marker transpose

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerRangeSwapDemo
{
    // The sample creates a DataTable of quarterly sales, builds an Excel template with a smart marker that uses the Range syntax and the ?SwapRowsAndColumns option, binds the DataTable to the marker name via WorkbookDesigner, processes the smart markers to import and transpose the data, saves the workbook as an XLSX file, and prints a portion of the transposed area to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare sample data in a DataTable
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Q1", typeof(double));
                dt.Columns.Add("Q2", typeof(double));
                dt.Columns.Add("Q3", typeof(double));
                dt.Columns.Add("Q4", typeof(double));

                dt.Rows.Add("Apple", 1200, 1300, 1250, 1400);
                dt.Rows.Add("Banana", 800, 950, 900, 1100);
                dt.Rows.Add("Cherry", 500, 600, 550, 650);

                // ------------------------------------------------------------
                // 2. Create a template workbook with a smart marker that uses
                //    the Range parameter and swaps rows/columns.
                // ------------------------------------------------------------
                Workbook templateWb = new Workbook();
                Worksheet ws = templateWb.Worksheets[0];
                ws.Name = "Template";

                // Place a title
                ws.Cells["A1"].PutValue("Sales Data (Transposed)");

                // Smart marker with Range and SwapRowsAndColumns option.
                // Syntax: &=[DataSourceName]!A1:D4?SwapRowsAndColumns
                // The range (A1:D4) covers the whole data table (including header).
                // The option tells Aspose.Cells to transpose the data while importing.
                ws.Cells["A3"].PutValue("&=Data!A1:E4?SwapRowsAndColumns");

                // ------------------------------------------------------------
                // 3. Set up WorkbookDesigner, bind the data source and process.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWb);

                // Bind the DataTable to the name "Data" used in the smart marker.
                designer.SetDataSource("Data", dt);

                // Process the smart markers – this will import the data,
                // swapping rows and columns as requested.
                designer.Process();

                // ------------------------------------------------------------
                // 4. Save the result and optionally display the transposed data.
                // ------------------------------------------------------------
                string outputPath = "SmartMarkerRangeSwapResult.xlsx";
                templateWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Verify by printing the transposed area to console.
                // After swapping, original rows become columns.
                Console.WriteLine("\nTransposed data in the resulting sheet:");
                Worksheet resultWs = templateWb.Worksheets["Template"];
                // Determine the used range (starting from A3 where the marker was placed)
                int startRow = 2; // zero‑based index for row 3 (A3)
                int startCol = 0; // column A

                // Print a few rows/columns to show the effect
                for (int r = startRow; r < startRow + 6; r++) // arbitrary limit for demo
                {
                    for (int c = startCol; c < startCol + 6; c++)
                    {
                        Cell cell = resultWs.Cells[r, c];
                        if (cell == null || cell.Value == null)
                            break;

                        Console.Write($"{cell.StringValue}\t");
                    }
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
