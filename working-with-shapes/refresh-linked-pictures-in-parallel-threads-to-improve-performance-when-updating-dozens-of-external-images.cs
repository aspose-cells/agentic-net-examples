using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RefreshLinkedPicturesParallel
{
    class Program
    {
        /// <summary>
        /// Refreshes all linked pictures in a workbook using parallel execution.
        /// This improves performance when a workbook contains dozens of external images.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Adjust the paths below to point to your actual input and output files.
            // -----------------------------------------------------------------
            string inputFile = "input.xlsx";
            string outputFile = "output_refreshed.xlsx";

            // Validate input file existence
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Process each worksheet in parallel
                Parallel.ForEach(workbook.Worksheets, worksheet =>
                {
                    var linkedPictures = new List<Picture>();

                    // Collect pictures that are linked to external files (using reflection for compatibility)
                    foreach (Picture picture in worksheet.Pictures)
                    {
                        try
                        {
                            bool isLinked = false;
                            PropertyInfo linkedProp = picture.GetType().GetProperty("IsLinkedToFile", BindingFlags.Public | BindingFlags.Instance);
                            if (linkedProp != null && linkedProp.PropertyType == typeof(bool))
                            {
                                isLinked = (bool)linkedProp.GetValue(picture);
                            }
                            else
                            {
                                // If the property does not exist, assume the picture might be linked.
                                // This fallback ensures older versions still attempt an update.
                                isLinked = true;
                            }

                            if (isLinked)
                            {
                                linkedPictures.Add(picture);
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error inspecting picture on sheet \"{worksheet.Name}\": {ex.Message}");
                        }
                    }

                    // Refresh each linked picture in parallel
                    Parallel.ForEach(linkedPictures, picture =>
                    {
                        try
                        {
                            MethodInfo updateMethod = picture.GetType().GetMethod("UpdateLinkedImage", BindingFlags.Public | BindingFlags.Instance);
                            if (updateMethod != null)
                            {
                                updateMethod.Invoke(picture, null);
                                Console.WriteLine(
                                    $"Refreshed picture on sheet \"{worksheet.Name}\" at position ({picture.UpperLeftRow}, {picture.UpperLeftColumn}).");
                            }
                            else
                            {
                                Console.WriteLine(
                                    $"Update method not found for picture on sheet \"{worksheet.Name}\"; skipping.");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine(
                                $"Failed to refresh picture on sheet \"{worksheet.Name}\": {ex.Message}");
                        }
                    });
                });

                // Save the updated workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}