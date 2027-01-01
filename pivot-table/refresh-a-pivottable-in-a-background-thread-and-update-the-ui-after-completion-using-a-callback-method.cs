// Title: Refresh an Excel PivotTable on a background thread with Aspose.Cells for .NET and save the workbook via a callback
// Common Searches: c# aspnet refresh pivot table on a separate thread using Aspose.Cells | aspose.cells how to refresh a pivot table without blocking the UI | run pivot table refresh asynchronously with Task.Run and callback in .NET | save refreshed workbook with custom suffix after pivot refresh Aspose.Cells | handle exceptions during Aspose.Cells pivot table refresh in C#
// Tags: aspose.cells pivot table refresh background thread | c# async pivot table refresh callback | aspose.cells calculate data after pivot refresh | save refreshed workbook as xlsx aspnet | exception handling pivot refresh aspose.cells

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRefreshDemo
{
    // The example loads an Excel workbook, locates the first worksheet containing a PivotTable, and refreshes that PivotTable on a background thread using Task.Run with PivotTableRefreshOption followed by CalculateData. Any exception is captured, and a callback method saves the refreshed workbook as a new file with a "_Refreshed" suffix, then disposes resources.
    class Program
    {
        private static Workbook _workbook;
        private static PivotTable _pivotTable;
        private static Exception _refreshException;

        static async Task Main(string[] args)
        {
            try
            {
                Console.WriteLine("Aspose.Cells PivotTable Refresh Demo (Console)");
                Console.Write("Enter the full path of the Excel workbook containing a PivotTable: ");
                string filePath = Console.ReadLine()?.Trim('"');

                if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                {
                    Console.WriteLine("File not found or path is invalid.");
                    return;
                }

                // Load workbook
                _workbook = new Workbook(filePath);

                // Locate first worksheet with at least one PivotTable
                Worksheet pivotSheet = null;
                foreach (Worksheet ws in _workbook.Worksheets)
                {
                    if (ws.PivotTables.Count > 0)
                    {
                        pivotSheet = ws;
                        break;
                    }
                }

                if (pivotSheet == null)
                {
                    Console.WriteLine("No PivotTable found in the selected workbook.");
                    return;
                }

                // Use the first PivotTable for the demo
                _pivotTable = pivotSheet.PivotTables[0];

                Console.WriteLine("Refreshing PivotTable in background...");

                // Refresh asynchronously and wait for completion
                await RefreshPivotAsync(_pivotTable, OnRefreshCompleted);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <param name="pivot">PivotTable to refresh.</param>
        /// <param name="callback">Method to call after refresh completes.</param>
        private static async Task RefreshPivotAsync(PivotTable pivot, Action callback)
        {
            await Task.Run(() =>
            {
                try
                {
                    // Prepare refresh options (default values are fine for most scenarios)
                    var refreshOption = new PivotTableRefreshOption();

                    // Refresh data from the source and recalculate the pivot
                    pivot.Refresh(refreshOption);
                    // CalculateData must be called after Refresh to push data into the worksheet
                    pivot.CalculateData();
                }
                catch (Exception ex)
                {
                    // Capture any exception so the UI can report it
                    _refreshException = ex;
                }
            });

            // Invoke the callback after background work finishes
            callback?.Invoke();
        }

        /// <summary>
        /// Callback executed after the background refresh completes.
        /// Updates the console and saves the workbook.
        /// </summary>
        private static void OnRefreshCompleted()
        {
            try
            {
                if (_refreshException != null)
                {
                    Console.WriteLine($"Error during PivotTable refresh: {_refreshException.Message}");
                }
                else
                {
                    // Save the refreshed workbook next to the original file with a suffix
                    string originalPath = _workbook.FileName;
                    if (string.IsNullOrEmpty(originalPath))
                    {
                        // If the workbook was loaded from a stream, ask for a save location
                        Console.Write("Enter the full path where the refreshed workbook should be saved: ");
                        originalPath = Console.ReadLine()?.Trim('"');
                    }

                    string directory = Path.GetDirectoryName(originalPath);
                    string filenameWithoutExt = Path.GetFileNameWithoutExtension(originalPath);
                    string newPath = Path.Combine(directory ?? ".", $"{filenameWithoutExt}_Refreshed.xlsx");

                    _workbook.Save(newPath, SaveFormat.Xlsx);
                    Console.WriteLine($"PivotTable refreshed successfully.\nSaved as: {newPath}");
                }
            }
            finally
            {
                // Clean up resources
                _workbook?.Dispose();
            }
        }
    }
}
