using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ExurbFinder
{
    public class MetaData
    {
        private static List<MetaData> CapturedMetaData = new List<MetaData>();

        private string parentFileName;
        private int pageID;
        private string smallExurb;
        private string mediumExurb;
        private string largeExurb;

        public MetaData(string parentFileName, int pageID, string smallExurb, string mediumExurb, string largeExurb)
        {
            this.parentFileName = parentFileName;
            this.pageID = pageID;
            this.smallExurb = smallExurb;
            this.mediumExurb = mediumExurb;
            this.largeExurb = largeExurb;
        }

        private static int smallExurbVal = 200;
        private static int MedExurbVal = 800;

        internal static MetaData CreateEntryDoc(Application app, Document wordDoc, string exurb, Paragraph paragraph, string targetFile)
        {
            //if here, there exists at LEAST one case insensitive hit of the text
            //create the needed 
            //string smallExurb = ScrapeSmallExurbDOC(paragraph.Range.Text, exurb);
            string smallExurb = ScrapeExurb(paragraph.Range.Text, exurb, smallExurbVal);
            string MedExurb = ScrapeExurb(paragraph.Range.Text, exurb, MedExurbVal);
            int currentPageNumber = wordDoc.ActiveWindow.Selection.Information[WdInformation.wdActiveEndPageNumber];
            MetaData retunreingObj = null;
            if (CapturedMetaData.Count == 0)
            {
                string pageText = extractPageText(app, wordDoc, currentPageNumber);
                retunreingObj = new MetaData(targetFile, currentPageNumber, smallExurb, MedExurb, pageText);
                CapturedMetaData.Add(retunreingObj);
            }
            else
            {
                MetaData lastEntry = CapturedMetaData.Last();
                if (lastEntry.SameFileAndPage(targetFile, currentPageNumber))
                {
                    //same page, means just do a copy of all the text stuff
                    retunreingObj = new MetaData(targetFile, currentPageNumber, smallExurb, MedExurb, lastEntry.GetData(DataType.LARGE));
                    CapturedMetaData.Add(retunreingObj);
                }
            }

            //AddMetaEntry(wordDoc, targetFile, smallExurb, MedExurb);
            //paragraph.
            //int page = p.Range.Information[wordDoc.WdInformation.wdActiveEndAdjustedPageNumber];

            int ab = 4;

            return retunreingObj;
        }

        private bool SameFileAndPage(string targetFile, int currentPageNumber)
        {
            bool returnungBool = false;
            if (parentFileName == targetFile)
                returnungBool = true;
            else if (pageID == currentPageNumber)
                returnungBool = true;
            return returnungBool;
        }

        private string GetData(DataType dataOp)
        {
            string retrungStr = string.Empty;
            switch (dataOp)
            {
                case DataType.SMALL:
                    retrungStr = smallExurb;
                    break;
                case DataType.MEDIUM:
                    retrungStr = mediumExurb;
                    break;
                case DataType.LARGE:
                    retrungStr = largeExurb;
                    break;
            }
            return retrungStr;
        }

        internal string GetSExu()
        {
            return smallExurb;
        }

        internal string GetMExu()
        {
            return mediumExurb;
        }

        internal string GetPage()
        {
            return pageID.ToString();
        }

        internal string GetLExu()
        {
            return largeExurb;
        }


        internal string GetFName()
        {
            return Path.GetFileName(parentFileName);
        }

        private static string extractPageText(Application app, Document doc, int pageNumber)
        {
            string pageText = string.Empty;
            try
            {
                object missing = System.Reflection.Missing.Value;
                // Ensure the page number is valid
                if (pageNumber > 0 && pageNumber <= doc.ComputeStatistics(WdStatistic.wdStatisticPages, false))
                {
                    // Go to the start of the desired page
                    object startPage = pageNumber;
                    object endPage = pageNumber + 1; // To get the range of the current page

                    Range pageRange = doc.Range();

                    // Move the start of the range to the beginning of the specified page
                    pageRange.Start = doc.GoTo(WdGoToItem.wdGoToPage, WdGoToDirection.wdGoToAbsolute, ref startPage, ref missing).Start;

                    // If not the last page, set the end of the range to the beginning of the next page minus one character
                    if (pageNumber < doc.ComputeStatistics(WdStatistic.wdStatisticPages, false))
                    {
                        pageRange.End = doc.GoTo(WdGoToItem.wdGoToPage, WdGoToDirection.wdGoToAbsolute, ref endPage, ref missing).Start - 1;
                    }
                    else // If it's the last page, the range naturally extends to the end of the document
                    {
                        pageRange.End = doc.Content.End;
                    }

                    pageText = pageRange.Text;
                }
                else
                {
                    Console.WriteLine($"Page number {pageNumber} is out of range.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            return pageText;
           
        }



        private static string ScrapeExurb(string text, string exurb, int maxLength)
        {
            //get the sentence where exurb live, max 20 chars
            string returningStr = string.Empty;
            string[] sentences = text.Split('.');
            if (sentences == null || sentences.Length < 1)
            {
                //debug!!!
                int abs = 4;
            }
            else
            {
                string trimedExurb = exurb.Trim();
                foreach (string line in sentences)
                {
                    if (line.IndexOf(trimedExurb, StringComparison.CurrentCultureIgnoreCase) >= 0)
                    {
                        if (line.Length <= maxLength)
                        {
                            //just pop in the line, work done
                            returningStr = line;
                        }
                        else
                        {
                            //if here, get the text in the middle
                            //user greedy algorithm
                            returningStr = ScrapeGreedyAlg(line, trimedExurb, maxLength);
                        }
                        break;
                    }
                }
            }

            return returningStr;
        }


        private static string ScrapeGreedyAlg(string line, string exurb, int maxLength)
        {
            //greedy algorith
            //line is too long and we need only 20 chars
            //foreach (char charToReplace in replaceChars)
            //    line = line.Replace(charToReplace, ' '); // Replace with a single space

            string[] words = line.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            string retunringStr = string.Empty;
            int rootIndex = -1;
            for (int i = 0; i < words.Length; i++)
            {
                if (words[i].Equals(exurb, StringComparison.OrdinalIgnoreCase))
                {
                    rootIndex = i;
                    break;
                }
            }



            if (rootIndex == -1)
            {
                //debug!!
            }
            else
            {
                retunringStr = words[rootIndex];
                int totalWords = words.Length;
                int icnrementor = 1;
                bool leftSideCapped = false;
                bool rightSideCapped = false;
                while (true)
                {
                    //add text to the left, add text to the right
                    try
                    {
                        if (leftSideCapped == false)
                        {
                            if ((rootIndex - icnrementor) >= 0)
                                retunringStr = $"{words[rootIndex - icnrementor]} {retunringStr}";
                            else
                                leftSideCapped = true;
                        }

                        if (retunringStr.Length >= maxLength)
                            break;

                        if (rightSideCapped == false)
                        {
                            if ((rootIndex + icnrementor) < totalWords)
                                retunringStr = $"{retunringStr} {words[rootIndex + icnrementor]}";
                            else
                                rightSideCapped = true;
                        }

                        if (retunringStr.Length >= maxLength)
                            break;

                        if (rightSideCapped && leftSideCapped)
                            break;

                        icnrementor++;
                    }
                    catch (Exception ex)
                    {
                        string msg = ex.Message;
                        break;
                    }

                }
            }

            return retunringStr;
        }

        private class FilePageText
        {
            private string filePath;
            private int page;
            private string Text;

            public FilePageText(string filePath, int page, string Text)
            {
                this.filePath = filePath;
                this.page = page;
                this.Text = Text;
            }
        }

        private enum DataType
        {
            SMALL,
            MEDIUM,
            LARGE
        };
    }
}