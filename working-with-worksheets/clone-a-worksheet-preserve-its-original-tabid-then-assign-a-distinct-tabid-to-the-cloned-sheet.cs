using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output workbooks
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a new one with sample data
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "OriginalSheet";
            ws.Cells["A1"].PutValue("Sample Data");
            ws.Cells["B1"].PutValue(123);
            // Set a known TabId to demonstrate preservation
            ws.TabId = 101;
            Console.WriteLine($"Created new workbook with sheet \"{ws.Name}\" (TabId = {ws.TabId}).");
        }

        // Ensure there is at least one worksheet to clone
        if (workbook.Worksheets.Count == 0)
        {
            Console.WriteLine("The workbook contains no worksheets to clone.");
            return;
        }

        // Access the first worksheet (the one we will clone)
        Worksheet original = workbook.Worksheets[0];
        int originalTabId = original.TabId;
        Console.WriteLine($"Original worksheet \"{original.Name}\" TabId = {originalTabId}");

        // Clone the worksheet using AddCopy (creates a copy of the source sheet)
        Worksheet cloned = null;
        try
        {
            int clonedIndex = workbook.Worksheets.AddCopy(original.Index);
            cloned = workbook.Worksheets[clonedIndex];
            Console.WriteLine($"Cloned worksheet initially has name \"{cloned.Name}\" and TabId = {cloned.TabId}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to clone worksheet: {ex.Message}");
            return;
        }

        // Determine a distinct TabId for the cloned sheet
        int newTabId = originalTabId + 1;
        while (IsTabIdUsed(workbook, newTabId))
        {
            newTabId++;
        }

        // Assign the new TabId and rename the cloned sheet
        cloned.TabId = newTabId;
        cloned.Name = original.Name + "_Copy";

        Console.WriteLine($"Cloned worksheet renamed to \"{cloned.Name}\" and assigned new TabId = {cloned.TabId}");

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    // Helper method to check whether a TabId is already used in the workbook
    static bool IsTabIdUsed(Workbook wb, int tabId)
    {
        foreach (Worksheet ws in wb.Worksheets)
        {
            if (ws.TabId == tabId)
                return true;
        }
        return false;
    }
}