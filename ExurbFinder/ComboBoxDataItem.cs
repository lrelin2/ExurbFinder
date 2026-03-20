using System.Data;

namespace ExurbFinder
{
    class ComboBoxDataItem
    {
        public static string ColumnName1_fname = "FileName";
        public static string ColumnName2_Exurb = "Exurb";
        public static string ColumnName3_ToolTipPopOut = "MediumExurb";
        public static string ColumnName4_PageNum = "PageNum";
        public static string ColumnName5_FullText = "FullText";

        public int Id { get; set; }
        public string FileName { get; set; }
        public string Exurb { get; set; }
        public string Extra { get; set; }

        // This property will be used for DisplayMember
        public string DisplayValue
        {
            get { return $"{FileName} - {Exurb} ({Extra})"; }
        }


        public static DataTable initDT()
        {
            DataTable dt = new DataTable();
            dt.Columns.Add(new DataColumn(ColumnName1_fname, typeof(string)) { Caption = ColumnName1_fname });
            dt.Columns.Add(new DataColumn(ColumnName2_Exurb, typeof(string)) { Caption = ColumnName2_Exurb });
            //the three below you shall hide!
            dt.Columns.Add(new DataColumn(ColumnName3_ToolTipPopOut, typeof(string)) { Caption = ColumnName3_ToolTipPopOut });
            dt.Columns.Add(new DataColumn(ColumnName4_PageNum, typeof(string)) { Caption = ColumnName4_PageNum });
            dt.Columns.Add(new DataColumn(ColumnName5_FullText, typeof(string)) { Caption = ColumnName5_FullText });

            return dt;
        }
    }
}
