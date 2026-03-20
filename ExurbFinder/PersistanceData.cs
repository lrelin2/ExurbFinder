using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text;
using System.Threading.Tasks;

namespace ExurbFinder
{
    public class PersistanceData
    {
        public static string DefaultTestName = "Docker";
        public static string DefaultTestDir = @"C:\proj\";

        internal static string[] LoadPreviousSettings_Test()
        {
            string[] retruningData = new string[] { DefaultTestName, DefaultTestDir };
            try
            {
                DataPersistence ab = new DataPersistence();
                string temp = ab.getAnyExpectionMessages();
                if (string.IsNullOrEmpty(temp))
                {
                    retruningData = ab.getLastTests();
                }

            }
            catch
            {
                retruningData = new string[] { DefaultTestName, DefaultTestDir };
            }

            return retruningData;
        }
    }

    class DataPersistence
    {
        //Environment.UserName
        private string rootTestFolder = $"C:\\Users\\{Environment.UserName}\\Documents\\";
        private string thisSettingsFile = "ExurbFinder.dat";
        private IFormatter formatter;// = new BinaryFormatter();
        private SerData dataObject;
        private string errorMsg = "";


        public DataPersistence(string data1, string data2)
        {
            string outFile = $"{rootTestFolder}{thisSettingsFile}";
            formatter = new BinaryFormatter();
            Stream stream = new FileStream(outFile, FileMode.Create, FileAccess.Write);

            dataObject = new SerData(data1, data2);
            try
            {
                formatter.Serialize(stream, dataObject);
                stream.Close();
            }
            catch (Exception ex)
            {
                errorMsg = ex.Message;
            }
        }

        public DataPersistence()
        {
            //constructor
            //check if file exists, if not, create default
            string outFile = $"{rootTestFolder}{thisSettingsFile}";
            formatter = new BinaryFormatter();
            if (File.Exists(outFile))
            {
                //cool, file exists, load it!
                try
                {
                    Stream stream = new FileStream(outFile, FileMode.Open);
                    dataObject = (SerData)formatter.Deserialize(stream);
                    stream.Close();
                }
                catch (Exception ex)
                {
                    errorMsg = ex.Message;
                }

            }
            else
            {
                //create a default file
                Stream stream = new FileStream(outFile, FileMode.Create, FileAccess.Write);

                dataObject = new SerData(PersistanceData.DefaultTestName, PersistanceData.DefaultTestDir);
                try
                {
                    formatter.Serialize(stream, dataObject);
                    stream.Close();
                }
                catch (Exception ex)
                {
                    errorMsg = ex.Message;
                }

            }
        }

        internal string[] getLastTests()
        {
            string[] retData = new string[] { dataObject.Text, dataObject.Path };
            return retData;
        }


        public string getAnyExpectionMessages()
        {
            string returningStr = errorMsg.Trim();
            errorMsg = "";
            return returningStr;
        }
    }

    [Serializable()]
    public class SerData
    {
        public string Text;
        public string Path;
        public SerData(string text, string path)
        {
            Text = text;
            Path = path;
        }
    }
}