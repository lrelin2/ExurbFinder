using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExurbFinder
{
    public partial class Form1 : Form
    {

        private DataTable dt;
        public Form1()
        {
            InitializeComponent();
            try
            {
                string[] testAndDir = PersistanceData.LoadPreviousSettings_Test();
                this.Exurb.Text = testAndDir[0];
                this.Location.Text = testAndDir[1];
            }
            catch (Exception ex)
            {

            }

            dt = ComboBoxDataItem.initDT();
            dataGridView1.DataSource = dt;
            dataGridView1.Columns[ComboBoxDataItem.ColumnName2_Exurb].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

            dataGridView1.Columns[ComboBoxDataItem.ColumnName3_ToolTipPopOut].Visible = false;
            dataGridView1.Columns[ComboBoxDataItem.ColumnName4_PageNum].Visible = false;
            dataGridView1.Columns[ComboBoxDataItem.ColumnName5_FullText].Visible = false;
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void Search_Click(object sender, EventArgs e)
        {
            //when this is called
            //you shall do the following
            //pass the exurb you are looking for
            //pass the location that you are looking for
            //finally the file type
            //call in the reader operation and wait for results to populate
            dataGridView1.ClearSelection();

            try
            {
                while (dataGridView1.Rows.Count > 1)
                {
                    dataGridView1.Rows.Remove(dataGridView1.Rows[0]);
                }
            }
            catch (Exception ex)
            {
                string err = ex.Message;
                int ab = 4;
            }

            string sendingLocation = Location.Text;

            try
            {
                DataPersistence data = new DataPersistence(this.Exurb.Text, this.Location.Text);

            }
            catch (Exception ex)
            {

            }
            btn_Abort.Enabled = true;
            Search_BTN.Enabled = false;

            Task myTask = Task.Run(() => Helper.SearchFiles(this, $" {Exurb.Text.Trim()} ", sendingLocation, WhichOp()));
        }

        private radioChoice[] WhichOp()
        {
            bool noneSelected = true;
            List<radioChoice> compileList = new List<radioChoice>();
            //radioChoice retungOp[] = radioChoice.NONE;

            if (chkbx_PDF.Checked)
            {
                compileList.Add(radioChoice.PDF);
                noneSelected = false;
            }

            if (chkbx_DOC.Checked)
            {
                compileList.Add(radioChoice.DOC);
                noneSelected = false;
            }

            if (chkbx_DOCX.Checked)
            {
                compileList.Add(radioChoice.DOCX);
                noneSelected = false;
            }

            if (chkbx_ALL.Checked)
            {
                compileList.Add(radioChoice.ALL);
                noneSelected = false;
            }

            if (noneSelected)
                compileList.Add(radioChoice.NONE);

            return compileList.ToArray();
        }

        public void AppendText(string msg)
        {
            textBox1.Invoke((Action)delegate
            {
                textBox1.AppendText($"\r\n{msg}");
            });
        }

        public enum radioChoice
        {
            DOC,
            DOCX,
            PDF,
            ALL,
            NONE
        }


        internal void addDataEntry(MetaData dataEntry)
        {
            if (dataEntry != null)
            {
                dataGridView1.Invoke((Action)delegate
                {
                    dt.Rows.Add(new[] {
                    dataEntry.GetFName(),
                    dataEntry.GetSExu(),
                    dataEntry.GetMExu(),
                    dataEntry.GetPage(),
                    dataEntry.GetLExu() });

                });
            }
            else
            {
                int debugme = 4;
            }

        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //this is the single click
            //means pop in the medium text into the text area
            int selectedRowIndex = int.Parse(e.RowIndex.ToString());
            int selectedColIndex = int.Parse(e.ColumnIndex.ToString());
            DataGridViewRow specificRow = GetSpecficRow(selectedRowIndex);
            if (selectedColIndex == 0)
            {
                //if here, we clicked on the file bit
                //print file name in the text area
                string FileName = (string)specificRow.Cells[1].Value;
                richTextBox1.Text = "";
                richTextBox1.AppendText($"The file where data was extracted is below:\r\n\r\n{FileName}\r\n");
            }
            else if (selectedColIndex == 1)
            {
                //if here, we clicked on the exurb bit
                string medExurb = (string)specificRow.Cells[2].Value;
                MagicBold(medExurb, Exurb.Text.Trim());
            }
        }

        private void dataGridView1_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int selectedRowIndex = int.Parse(e.RowIndex.ToString());

            DataGridViewRow specificRow = GetSpecficRow(selectedRowIndex);
            string medExurb = (string)specificRow.Cells[4].Value;

            MagicBold(medExurb, Exurb.Text.Trim());
        }

        private void dataGridView1_SelectionChanged(object sender, EventArgs e)
        {
            int selectedRowIndex = 0;
            if (dataGridView1.CurrentRow.Index > selectedRowIndex)
            {
                selectedRowIndex = dataGridView1.CurrentRow.Index;
                DataGridViewRow specificRow = GetSpecficRow(selectedRowIndex);

                if (Convert.IsDBNull(specificRow.Cells[2].Value) == false)
                {
                    string medExurb = (string)specificRow.Cells[2].Value;
                    MagicBold(medExurb, Exurb.Text.Trim());
                }
            }
        }

        private DataGridViewRow GetSpecficRow(int selectedRowIndex)
        {
            //set selected cell to light green
            //set row color to grey to show it's been viewed.
            dataGridView1.Rows[selectedRowIndex].DefaultCellStyle.SelectionBackColor = Color.LightGreen;

            DataGridViewCellStyle rowStyle = new DataGridViewCellStyle();
            rowStyle.BackColor = Color.LightGray; // Set your desired color
            dataGridView1.Rows[selectedRowIndex].DefaultCellStyle = rowStyle;
            return dataGridView1.Rows[selectedRowIndex];
        }

        private void MagicBold(string ExurbToProcess, string wordToFind)
        {

            string[] ExurbSplitUp = ExurbToProcess.Split(new string[] { wordToFind }, StringSplitOptions.None);
            richTextBox1.Text = "";
            richTextBox1.SelectionFont = new Font(richTextBox1.Font, FontStyle.Regular);
            richTextBox1.AppendText(ExurbSplitUp[0]);
            string lastWord = string.Empty;
            string currentWord = string.Empty;
            bool LeftIsLetter = false;
            bool RightIsLetter = false;
            for (int i = 1; i < ExurbSplitUp.Length - 1; i++)
            {
                lastWord = ExurbSplitUp[i - 1];
                currentWord = ExurbSplitUp[i];
                LeftIsLetter = false;
                RightIsLetter = false;

                if (lastWord.Length > 1)
                {
                    if (Char.IsLetter(lastWord[lastWord.Length - 1]))
                        LeftIsLetter = true;
                }

                if (currentWord.Length > 1)
                {
                    if (Char.IsLetter(currentWord[0]))
                        RightIsLetter = true;
                }

                if (LeftIsLetter == false && RightIsLetter == false)
                {
                    //if here then we found an isolated section where wordToFind exists!
                    //now bold it
                    richTextBox1.SelectionFont = new Font(richTextBox1.Font, FontStyle.Bold);
                    richTextBox1.AppendText(wordToFind);
                    richTextBox1.SelectionFont = new Font(richTextBox1.Font, FontStyle.Regular);
                    richTextBox1.AppendText(currentWord);
                }
                else
                {
                    richTextBox1.AppendText(wordToFind);
                    richTextBox1.AppendText(currentWord);
                }
            }
            richTextBox1.SelectionFont = new Font(richTextBox1.Font, FontStyle.Bold);
            richTextBox1.AppendText(wordToFind);
            richTextBox1.SelectionFont = new Font(richTextBox1.Font, FontStyle.Regular);
            richTextBox1.AppendText(ExurbSplitUp[ExurbSplitUp.Length - 1]);
        }

        private void btn_Abort_Click(object sender, EventArgs e)
        {
            //when clicked
            //you shall gracefully allow all of the Doc searching to stop, and close up shop.
            Helper.AbortSearchCommand();
            btn_Abort.Enabled = false;
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            Helper.CloseUpShop();
        }
    }
}
