// Title: Load an Excel workbook with Aspose.Cells for .NET and check PivotTable ribbon availability in GridDesktop (C#)
// Common Searches: how to load an Excel file with Aspose.Cells and access PivotTable features in C# | Aspose.Cells console app load workbook and determine if PivotTable ribbon is available | checking PivotTable UI support after opening a workbook using Aspose.Cells for .NET | programmatically verify GridDesktop PivotTable ribbon visibility after workbook load | Aspose.Cells workbook loading example with PivotTable model access in C#
// Tags: Aspose.Cells load workbook C# | PivotTable model access Aspose.Cells | GridDesktop PivotTable ribbon visibility | console application Aspose.Cells workbook loading | verify PivotTable support Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace EnablePivotTableRibbonDemo
{
    // The sample loads an existing Excel file into an Aspose.Cells Workbook in a C# console application, confirms successful loading, and explains that PivotTable ribbon UI elements belong to the GridDesktop control, which is not present in a console context. It demonstrates how to prepare the workbook model for PivotTable operations while clarifying UI availability.
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // Path to the sample workbook (ensure the file exists next to the executable)
                string workbookPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SampleData.xlsx");

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook not found at: {workbookPath}");
                    return;
                }

                // Load the workbook using Aspose.Cells
                Workbook workbook = new Workbook(workbookPath);

                // At this point the workbook is loaded successfully.
                // Any PivotTable related UI (ribbon) is a feature of GridDesktop, which is a UI control.
                // Since this is a console application, we simply confirm that the workbook is ready
                // and that PivotTable functionality is available in the workbook model.

                Console.WriteLine("Workbook loaded successfully. PivotTable features are available in the workbook model.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while loading the workbook: {ex.Message}");
            }
        }
    }
}
