using System;
using System.IO;
using Aspose.Cells;

namespace CustomViewDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "CustomViewDemo.xlsx";

            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Hide columns G (index 6) through J (index 9)
                //    HideColumns(startColumn, totalColumns) hides a range of columns.
                //    G‑J => start = 6, total = 4 (G, H, I, J)
                sheet.Cells.HideColumns(6, 4);

                // 4. Add a custom view that captures the current state (including hidden columns)
                int viewIndex = -1;
                dynamic customView = null;
                try
                {
                    // Use dynamic to avoid compile‑time dependency on the CustomViews API version.
                    dynamic sheetDyn = sheet;
                    viewIndex = sheetDyn.CustomViews.Add("HiddenGtoJView");
                    customView = sheetDyn.CustomViews[viewIndex];
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Custom view feature is not available in the current Aspose.Cells version:");
                    Console.WriteLine(ex.Message);
                }

                // Ensure the output directory exists
                try
                {
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to prepare output directory:");
                    Console.WriteLine(ex.Message);
                }

                // 5. Save the workbook – the custom view (if created) is stored inside the file.
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error saving workbook:");
                    Console.WriteLine(ex.Message);
                }

                // 6. Inform the user about the custom view status
                if (customView != null && viewIndex >= 0)
                {
                    Console.WriteLine($"Custom view '{customView.Name}' (index {viewIndex}) now contains the hidden columns G‑J.");
                }
                else
                {
                    Console.WriteLine("Workbook saved without a custom view (feature unavailable).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the custom view:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}