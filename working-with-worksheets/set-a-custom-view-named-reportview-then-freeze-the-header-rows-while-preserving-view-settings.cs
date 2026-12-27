using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomViewDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // default empty workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // -----------------------------------------------------------------
                // 2. Populate some sample data with header rows.
                // -----------------------------------------------------------------
                // Header rows (to be frozen)
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Category");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Price");

                // Sample data rows
                for (int i = 2; i <= 20; i++)
                {
                    sheet.Cells[i, 0].PutValue($"Item {i - 1}");
                    sheet.Cells[i, 1].PutValue("General");
                    sheet.Cells[i, 2].PutValue(10 + i);
                    sheet.Cells[i, 3].PutValue(5.99 + i);
                }

                // -----------------------------------------------------------------
                // 3. Freeze the header row (first row) while keeping the current view settings.
                // -----------------------------------------------------------------
                // Freeze panes at cell A2 (row index 1) – this freezes the first row.
                sheet.FreezePanes(1, 0, 1, 0);

                // -----------------------------------------------------------------
                // 4. Create a custom view named "ReportView" (if the API is available).
                // -----------------------------------------------------------------
                // Some older versions of Aspose.Cells do not expose the CustomViews collection.
                // Use reflection to access it safely.
                var customViewsProp = typeof(Worksheet).GetProperty("CustomViews");
                if (customViewsProp != null)
                {
                    // The property returns a CustomViewCollection.
                    var customViews = customViewsProp.GetValue(sheet, null);
                    var addMethod = customViews.GetType().GetMethod("Add");
                    if (addMethod != null)
                    {
                        // Add a new custom view and obtain its index.
                        int viewIndex = (int)addMethod.Invoke(customViews, null);
                        // Retrieve the newly added CustomView.
                        var viewIndexer = customViews.GetType().GetProperty("Item");
                        var reportView = viewIndexer.GetValue(customViews, new object[] { viewIndex });

                        // Set the view name.
                        var nameProp = reportView.GetType().GetProperty("Name");
                        nameProp?.SetValue(reportView, "ReportView", null);

                        // Preserve additional view settings.
                        var showGridLinesProp = reportView.GetType().GetProperty("ShowGridLines");
                        showGridLinesProp?.SetValue(reportView, sheet.IsGridlinesVisible, null);

                        var showRowColumnHeadersProp = reportView.GetType().GetProperty("ShowRowColumnHeaders");
                        showRowColumnHeadersProp?.SetValue(reportView, sheet.IsRowColumnHeadersVisible, null);

                        var showZerosProp = reportView.GetType().GetProperty("ShowZeros");
                        showZerosProp?.SetValue(reportView, sheet.DisplayZeros, null);

                        var zoomProp = reportView.GetType().GetProperty("Zoom");
                        zoomProp?.SetValue(reportView, sheet.Zoom, null);
                    }
                }
                else
                {
                    Console.WriteLine("Custom view feature is not available in the current Aspose.Cells version.");
                }

                // -----------------------------------------------------------------
                // 5. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "ReportViewDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Header row frozen and (if supported) custom view 'ReportView' created.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}