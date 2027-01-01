// Title: Process smart markers in hidden worksheets with WorkbookDesigner and unhide the sheets using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# process smart markers on a hidden worksheet | WorkbookDesigner include hidden sheets during smart marker processing | How to unhide Excel worksheets after WorkbookDesigner.Process in C# | Preserve unrecognized smart markers while processing hidden sheets with Aspose.Cells | C# example for smart marker replacement in hidden worksheets and later visibility
// Tags: WorkbookDesigner process hidden worksheets | smart markers hidden sheet Aspose.Cells | unhide worksheets after smart marker processing C# | Aspose.Cells preserve unrecognized markers | C# Excel hidden sheet data binding with smart markers

using System;
using System.Data;
using Aspose.Cells;

namespace WorkbookDesignerHiddenSheetsDemo
{
    // This example demonstrates how to add a hidden worksheet containing smart markers, bind a DataTable as the data source, process all smart markers—including those on hidden sheets—using WorkbookDesigner, and then make the previously hidden worksheets visible before saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a hidden worksheet with smart markers
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                // Add a new worksheet that will be hidden
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "HiddenData";

                // Hide the worksheet
                hiddenSheet.IsVisible = false; // Set to false to hide

                // Place a smart marker in the hidden sheet.
                // The marker will be replaced with data from the DataTable named "Data".
                hiddenSheet.Cells["A1"].PutValue("&=Data.Column1");
                hiddenSheet.Cells["A2"].PutValue("&=Data.Column2");

                // -----------------------------------------------------------------
                // 2. Prepare a DataTable that will be used as the data source
                // -----------------------------------------------------------------
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Column1", typeof(string));
                dt.Columns.Add("Column2", typeof(int));

                dt.Rows.Add("First", 100);
                dt.Rows.Add("Second", 200);
                dt.Rows.Add("Third", 300);

                // -----------------------------------------------------------------
                // 3. Configure WorkbookDesigner to process smart markers
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = workbook;

                // Set the DataTable as the data source. The table name ("Data") is used in the marker.
                designer.SetDataSource(dt);

                // Process all smart markers, including those in hidden worksheets.
                // The boolean parameter indicates whether to preserve unrecognized markers (true = preserve).
                designer.Process(true);

                // -----------------------------------------------------------------
                // 4. Unhide the previously hidden worksheet after processing
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (!ws.IsVisible)
                    {
                        ws.IsVisible = true;
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the resulting workbook
                // -----------------------------------------------------------------
                string outputPath = "ProcessedWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
