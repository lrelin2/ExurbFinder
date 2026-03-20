using System;
using System.Collections.Generic;
using System.IO;
using Word = Microsoft.Office.Interop.Word;
using System.Threading;
using System.Collections.Concurrent;
using System.Threading.Tasks;

namespace ExurbFinder
{
    class Helper
    {
        private static Form1 callingForm;
        private static int abortCommand = 0;
        private static ConcurrentBag<WordProcesObj> concurrentList = new ConcurrentBag<WordProcesObj>();

        public static void AbortSearchCommand()
        {
            Interlocked.Increment(ref abortCommand);
        }

        internal static void CloseUpShop()
        {
            foreach (WordProcesObj obj in concurrentList)
            {
                try
                {
                    obj.releaseResources();
                }
                catch (Exception ex)
                {

                }
            }
        }

        internal static void SearchFiles(Form1 form1, string exurb, string location, Form1.radioChoice[] operations)
        {
            bool sepeataePools = true;
            //when this is called, search for all files that match 'operation'
            //the directory to search is set in 'location'
            //when files are found
            //search inside of those files for the following test in 'exurb'
            callingForm = form1;
            if (sepeataePools)
            {
                string[][] filesFound = SearchLocalRepoSizeOptomized(location, operations);
                int totalCnt = filesFound[0].Length + filesFound[1].Length;
                jobCounter += totalCnt;
                callingForm.AppendText($"Total files found = [{totalCnt}]");
                if (filesFound[1].Length < 1)
                {
                    //no need for optimization I guess...
                    FindExurbs(filesFound[0], exurb);
                }
                else
                {
                    FindExurbsOptomized(filesFound, exurb);
                }
            }
            else
            {
                string[] filesFound = SearchLocalRepo(location, operations);
                callingForm.AppendText($"Total files found = [{filesFound.Length}]");
                FindExurbs(filesFound, exurb);
            }
        }

        private static int jobCounter = 0;

        private static void FindExurbsOptomized(string[][] filesFound, string exurb)
        {
            //send the smaller files to read via 

            Task ScanSmallerFilesTask = Task.Factory.StartNew(() =>
            {
                FindExurbs(filesFound[0], exurb);
            }, TaskCreationOptions.LongRunning);

            //for the long term tasks, lets user our own customized max thread pool
            //CustomThreadPool LongTermTask = new CustomThreadPool(5);
            //ThreadPool.SetMaxThreads(20, 20);
            string doc = ".doc";
            string docx = ".docx";
            string pdf = ".pdf";

            try
            {
                Parallel.ForEach(filesFound[1], new ParallelOptions { MaxDegreeOfParallelism = 4 }, item =>
                {
                    bool abortNotRecd = true;
                    if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                        abortNotRecd = false;
                    string someFile = item;
                    if (SafeToRead(someFile) == true && abortNotRecd)
                    {
                        string[] data = new string[] { someFile, exurb };
                        Task longRunningTask = null;
                        if (Path.GetExtension(someFile).Equals(doc, StringComparison.OrdinalIgnoreCase))
                        {
                            //Interlocked.Increment(ref jobCounter); // Increment before queuing
                            longRunningTask = Task.Factory.StartNew(() =>
                            {
                                //extractDOCTask, data
                                TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, true);
                                extractDOC(someFile, exurb);
                                TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, false);
                                Interlocked.Decrement(ref jobCounter); // Decrement after completion
                                Console.WriteLine("\t\tLongRunning task COMPPLETED!!!");
                            }, TaskCreationOptions.LongRunning);
                        }

                        if (Path.GetExtension(someFile).Equals(docx, StringComparison.OrdinalIgnoreCase))
                        {
                            //Interlocked.Increment(ref jobCounter); // Increment before queuing
                            longRunningTask = Task.Factory.StartNew(() =>
                            {
                                TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, true);
                                extractDOCX(someFile, exurb);
                                TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, false);
                                Interlocked.Decrement(ref jobCounter); // Decrement after completion
                                Console.WriteLine("\t\tLongRunning task COMPPLETED!!!");
                            }, TaskCreationOptions.LongRunning);
                        }

                        if (longRunningTask != null)
                            longRunningTask.Wait();
                    }
                    else
                    {
                        if (abortNotRecd == true)
                            callingForm.AppendText($"CANNOT OPEN = [{someFile}]");
                        Interlocked.Decrement(ref jobCounter); // Decrement we couldn't work the file....
                    }

                });
            }
            catch (OperationCanceledException)
            {
                Console.WriteLine("Task was canceled.");
            }


        }
        private static void FindExurbs(string[] filesFound, string exurb)
        {
            //bread and butter operation
            //here you need to check each file extension type to see if you are reading a
            //pdf, doc or docx flat file
            //then do whatever operation you need to extract the full paragraph exurb
            //also save file locaiton, and what page you found the data and such
            string doc = ".doc";
            string docx = ".docx";
            string pdf = ".pdf";

            try
            {
                Parallel.ForEach(filesFound, new ParallelOptions { MaxDegreeOfParallelism = 15 }, item =>
                {
                    bool abortNotRecd = true;
                    if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                        abortNotRecd = false;
                    string someFile = item;
                    if (SafeToRead(someFile) == true && abortNotRecd)
                    {
                        string[] data = new string[] { someFile, exurb };
                        TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, true);
                        if (Path.GetExtension(someFile).Equals(doc, StringComparison.OrdinalIgnoreCase))
                        {
                            extractDOC(someFile, exurb);
                        }

                        if (Path.GetExtension(someFile).Equals(docx, StringComparison.OrdinalIgnoreCase))
                        {
                            extractDOCX(someFile, exurb);
                        }

                        TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, false);
                        Interlocked.Decrement(ref jobCounter); // Decrement after completion
                        Console.WriteLine("\t\tShortRunning task COMPPLETED!!!");
                    }
                    else
                    {
                        if (abortNotRecd == true)
                            callingForm.AppendText($"CANNOT OPEN = [{someFile}]");
                        Interlocked.Decrement(ref jobCounter); // Decrement we couldn't work the file....
                    }

                });
            }
            catch (OperationCanceledException)
            {
                Console.WriteLine("Task was canceled.");
            }


            //preferred interlock method to seeing when all tasks have completed...
            while (Interlocked.CompareExchange(ref jobCounter, 0, 0) > 0)
            {
                Console.WriteLine($"WTG jobCounter:[{jobCounter}]");
                if (jobCounter > 50)
                    Thread.Sleep(50000);
                else
                    Thread.Sleep(5000);
            }
            Console.WriteLine($"WTG jobCounter:[{jobCounter}] completed!");
            callingForm.AppendText($"WTG jobCounter:[{jobCounter}] completed!");

            //you need this for those doc and api memory leaks
            GC.Collect(); // Force garbage collection
            GC.WaitForPendingFinalizers();

        }

        private static readonly object _lockObject = new object();
        private static int _startCnt = 0;
        private static int _endCnt = 0;

        private static void TrackStatus(string fileName, int tID, bool isStart)
        {
            Monitor.Enter(_lockObject);
            try
            {
                string format = "D3";
                if (isStart)
                    _startCnt++;
                else
                    _endCnt++;
                Console.WriteLine($"TID:[{tID.ToString(format)}] Open:[{_startCnt.ToString(format)}] Closed:[{_endCnt.ToString(format)}] filename: [{fileName}]");
            }
            finally
            {
                Monitor.Exit(_lockObject);
            }
        }

        public static void extractDOCTask(object data)
        {
            string[] dataAsArray = (string[])data;
            string someFile = dataAsArray[0];
            string exurb = dataAsArray[1];
            TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, true);
            extractDOC(someFile, exurb);
            TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, false);
            Interlocked.Decrement(ref jobCounter); // Decrement after completion
        }

        public static void extractDOCXTask(object data)
        {
            string[] dataAsArray = (string[])data;
            string someFile = dataAsArray[0];
            string exurb = dataAsArray[1];
            TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, true);
            extractDOCX(someFile, exurb);
            TrackStatus(someFile, Thread.CurrentThread.ManagedThreadId, false);
            Interlocked.Decrement(ref jobCounter); // Decrement after completion
        }


        private static void extractDOCX(string targetFile, string exurb)
        {
            //check for abort command
            if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                return;

            Word.Application app = null;
            Word.Document doc = null;
            try
            {
                callingForm.AppendText($"{FileProgress()} Opening [{Path.GetFileName(targetFile)}]");
                app = new Word.Application();
                doc = app.Documents.Open(targetFile, ReadOnly: true);
                concurrentList.Add(new WordProcesObj(app, doc));
                app.ActiveDocument.Activate();
                string trimedExurb = exurb.Trim();

                //This section is looking at text!!!!
                foreach (Word.Paragraph paragraph in doc.Paragraphs)
                {
                    if (paragraph.Range.Text.IndexOf(trimedExurb, StringComparison.CurrentCultureIgnoreCase) >= 0)
                    {
                        MetaData dataEntry = MetaData.CreateEntryDoc(app, doc, exurb, paragraph, targetFile);
                        callingForm.addDataEntry(dataEntry);
                    }

                    //check for abort command
                    if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                        break;
                }

                callingForm.AppendText($"{FileProgress()} Closing [{Path.GetFileName(targetFile)}]");
                doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                app.Quit();
            }
            catch (Exception ex)
            {
                callingForm.AppendText($"Exception on the file :[{targetFile}] error:[{ex.Message}] stack:[{ex.StackTrace}]");
                string issue = ex.Message;
            }
            finally
            {
                // Release COM objects
                if (doc != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                    doc = null;
                }
                if (app != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                    app = null;
                }
            }
        }

        private static void extractDOC(string targetFile, string exurb)
        {
            //check for abort command
            if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                return;

            Word.Application app = null;
            Word.Document doc = null;
            try
            {
                callingForm.AppendText($"{FileProgress()} Opening [{Path.GetFileName(targetFile)}]");
                app = new Word.Application();
                doc = app.Documents.Open(targetFile, ReadOnly: true);
                concurrentList.Add(new WordProcesObj(app, doc));
                app.ActiveDocument.Activate();
                string trimedExurb = exurb.Trim();

                //This section is looking at text!!!!
                foreach (Word.Paragraph paragraph in doc.Paragraphs)
                {
                    if (paragraph.Range.Text.IndexOf(trimedExurb, StringComparison.CurrentCultureIgnoreCase) >= 0)
                    {
                        MetaData dataEntry = MetaData.CreateEntryDoc(app, doc, exurb, paragraph, targetFile);
                        callingForm.addDataEntry(dataEntry);
                    }

                    //check for abort command
                    if (Interlocked.CompareExchange(ref abortCommand, 1, 0) > 1)
                        break;
                }
                ////End looking at text

                callingForm.AppendText($"{FileProgress()} Closing [{Path.GetFileName(targetFile)}]");
                doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                app.Quit();
            }
            catch (Exception ex)
            {
                callingForm.AppendText($"Exception on the file :[{targetFile}] error:[{ex.Message}] stack:[{ex.StackTrace}]");
                string issue = ex.Message;
            }
            finally
            {
                // Release COM objects
                if (doc != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                    doc = null;
                }
                if (app != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                    app = null;
                }
            }
        }

        private static string FileProgress()
        {
            return $"[Current Backlog = {jobCounter - 1}]";
        }

        private static string[][] SearchLocalRepoSizeOptomized(string directoryPath, Form1.radioChoice[] operations)
        {
            List<string> extensionList = new List<string>();
            foreach (Form1.radioChoice op in operations)
            {
                switch (op)
                {
                    case Form1.radioChoice.DOC:
                        extensionList.Add(".doc");
                        break;
                    case Form1.radioChoice.DOCX:
                        extensionList.Add(".docx");
                        break;
                    case Form1.radioChoice.PDF:
                        extensionList.Add(".pdf");
                        break;
                    case Form1.radioChoice.ALL:
                        extensionList.Add(".doc");
                        extensionList.Add(".docx");
                        extensionList.Add(".pdf");
                        break;
                    case Form1.radioChoice.NONE:
                        break;
                }
            }

            // Get all files in the specified directory and its subdirectories
            // and filter them based on the extension using case-insensitive comparison.

            string[] allFiles = DirectorySearch(directoryPath, extensionList.ToArray());
            long smaller80FileSizeSeperator = GetFileSizeSeperator(allFiles, 80);
            string[][] returningObj = new string[2][];
            if (smaller80FileSizeSeperator == -1)
            {
                //something went wrong, everything is going to be parallels...
                List<string> compileList = new List<string>();
                foreach (string file in allFiles)
                {
                    compileList.Add(file);
                }
                returningObj[0] = compileList.ToArray();
                returningObj[1] = new string[] { "" };
            }
            else
            {
                //if here, then we need to split the results into 2
                List<string> smallerFiles = new List<string>();
                List<string> largerFiles = new List<string>();
                foreach (string file in allFiles)
                {
                    FileInfo fileInfo = new FileInfo(file);
                    if (fileInfo.Length < smaller80FileSizeSeperator)
                    {
                        smallerFiles.Add(file);
                        //Console.WriteLine($"sml '{fileInfo.Length}'");
                    }
                    else
                    {
                        largerFiles.Add(file);
                        // Console.WriteLine($"lrg '{fileInfo.Length}'");
                    }
                }
                returningObj[0] = smallerFiles.ToArray();
                returningObj[1] = largerFiles.ToArray();
            }
            return returningObj;
        }

        private static long GetFileSizeSeperator(string[] files, int cutOffPercentage)
        {
            //this function shall find out what file size (in bytes) can be used to determine
            //to separate the small file size, and the large file size
            long returnVal = -1L;
            List<long> compileList = new List<long>();
            foreach (string file in files)
            {
                FileInfo fileInfo = new FileInfo(file);
                if (fileInfo.Exists)
                {
                    // Get the file size in bytes using the Length property
                    compileList.Add(fileInfo.Length);
                }
            }

            if (compileList.Count >= 1 && cutOffPercentage >= 1 && cutOffPercentage <= 99)
            {
                long[] tempArr = compileList.ToArray();
                int cutOff = (int)((tempArr.Length * cutOffPercentage) / 100.0);
                Array.Sort(tempArr);
                //at max have at the MOST 50 long term tasks
                if (cutOff < (compileList.Count - 50))
                {
                    //if here, that 50 max long term count needs to be used
                    returnVal = (long)tempArr[compileList.Count - 50];
                }
                else
                {
                    //if here, you can use the organic percentage, it's all good.
                    returnVal = (long)tempArr[cutOff];
                }
            }
            else
            {
                //will be returning -1 ....
            }

            return returnVal;
        }

        private static string[] SearchLocalRepo(string directoryPath, Form1.radioChoice[] operations)
        {
            List<string> extensionList = new List<string>();
            foreach (Form1.radioChoice op in operations)
            {
                switch (op)
                {
                    case Form1.radioChoice.DOC:
                        extensionList.Add(".doc");
                        break;
                    case Form1.radioChoice.DOCX:
                        extensionList.Add(".docx");
                        break;
                    case Form1.radioChoice.PDF:
                        extensionList.Add(".pdf");
                        break;
                    case Form1.radioChoice.ALL:
                        extensionList.Add(".doc");
                        extensionList.Add(".docx");
                        extensionList.Add(".pdf");
                        break;
                    case Form1.radioChoice.NONE:
                        break;
                }
            }


            // Get all files in the specified directory and its subdirectories
            // and filter them based on the extension using case-insensitive comparison.
            List<string> compileList = new List<string>();
            string[] files = DirectorySearch(directoryPath, extensionList.ToArray());

            foreach (string file in files)
            {
                compileList.Add(file);
            }
            return compileList.ToArray();
        }

        private static string[] DirectorySearch(string FilePath, string[] targetExtension)
        {
            List<string> compileList = new List<string>();
            string tempf = string.Empty;
            try
            {
                string tempFilepath = FilePath.Trim();
                tempf = $"dir Exists [{tempFilepath}]";

                DirectoryInfo d = new DirectoryInfo(tempFilepath); //Assuming Test is your Folder

                if (d.Exists)
                {
                    try
                    {
                        foreach (string currentExt in targetExtension)
                        {
                            FileInfo[] Files = d.GetFiles($"*{currentExt}"); //Getting Text files
                            foreach (FileInfo fInfo in Files)
                            {
                                string curFileExt = Path.GetExtension(fInfo.FullName);
                                if (string.Equals(curFileExt, currentExt, StringComparison.OrdinalIgnoreCase))
                                {
                                    compileList.Add(fInfo.FullName);
                                }
                            }
                        }
                    }
                    catch (System.Exception ex)
                    {
                        int debugMe = 4;
                    }

                    try
                    {
                        string[] subdirectories = Directory.GetDirectories(tempFilepath);
                        Console.WriteLine($"Subdirectories in '{tempFilepath}':");
                        foreach (string dir in subdirectories)
                        {
                            compileList.AddRange(DirectorySearch(dir, targetExtension));
                        }
                    }
                    catch (Exception ex) // Catch any other unexpected exceptions
                    {
                        Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                    }
                }

            }
            catch (System.Exception ex)
            {
                Console.WriteLine(ex.Message);
            }

            return compileList.ToArray();
        }

        private static bool SafeToRead(string srcFile)
        {
            //sometime you do NOT have read/write access
            //so before trying to add a file to a list of files you can do stuff with, check for access issues
            bool returningBool = false;
            if (File.Exists(srcFile))
            {
                try
                {
                    using (FileStream stream = File.Open(srcFile, FileMode.Open, FileAccess.Read))
                    {
                        //cool, you were able to read successfully!
                    }
                    returningBool = true; // <- File has been opened
                }
                catch (IOException)
                {
                    returningBool = false; // <- File failed to open
                }
            }

            return returningBool;
        }

        private class WordProcesObj
        {

            private Word.Application app = null;
            private Word.Document doc = null;

            public WordProcesObj(Word.Application app, Word.Document doc)
            {
                this.app = app;
                this.doc = doc;
            }

            internal void releaseResources()
            {
                try
                {
                    if (doc != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                }
                catch (Exception ex)
                {
                }

                try
                {
                    if (app != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                }
                catch (Exception ex)
                {
                }
            }
        }
    }

    public class CustomThreadPool
    {
        private readonly BlockingCollection<Action<string[]>> _taskQueue = new BlockingCollection<Action<string[]>>();
        private readonly Thread[] _workerThreads;
        private readonly CancellationTokenSource _cancellationTokenSource = new CancellationTokenSource();

        public CustomThreadPool(int threadCount)
        {
            _workerThreads = new Thread[threadCount];
            for (int i = 0; i < threadCount; i++)
            {
                _workerThreads[i] = new Thread(WorkerLoop) { IsBackground = true, Name = $"CustomPoolWorker-{i}" };
                _workerThreads[i].Start();
            }
        }

        private void WorkerLoop()
        {
            try
            {
                while (!_cancellationTokenSource.Token.IsCancellationRequested)
                {
                    //Action<string[]> task = _taskQueue.Take(_cancellationTokenSource.Token);
                    //task?.Invoke();

                    foreach (var action in _taskQueue.GetConsumingEnumerable())
                    {
                        string[] arguments = { "arg1", "arg2" }; // Example arguments
                        action(arguments);
                    }
                }
            }
            catch (OperationCanceledException)
            {
                // Thread pool is shutting down
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Worker thread error: {ex.Message}");
            }
        }
        //Action<string[]> actionDoc = ex
        public void EnqueueTask(Action<string[]> task)
        {
            _taskQueue.Add(task);
        }

        public void Shutdown()
        {
            _cancellationTokenSource.Cancel();
            foreach (var thread in _workerThreads)
            {
                thread.Join(); // Wait for threads to finish current tasks and exit
            }
            _taskQueue.CompleteAdding();
        }
    }
}

