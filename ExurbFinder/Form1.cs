using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExurbFinder
{
    partial class Form1
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            this.label1 = new System.Windows.Forms.Label();
            this.Exurb = new System.Windows.Forms.TextBox();
            this.Location = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.Search_BTN = new System.Windows.Forms.Button();
            this.panel1 = new System.Windows.Forms.Panel();
            this.dataGridView1 = new System.Windows.Forms.DataGridView();
            this.richTextBox1 = new System.Windows.Forms.RichTextBox();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.chkbx_PDF = new System.Windows.Forms.CheckBox();
            this.chkbx_DOC = new System.Windows.Forms.CheckBox();
            this.chkbx_DOCX = new System.Windows.Forms.CheckBox();
            this.chkbx_ALL = new System.Windows.Forms.CheckBox();
            this.btn_Abort = new System.Windows.Forms.Button();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(13, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(34, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Exurb";
            // 
            // Exurb
            // 
            this.Exurb.Location = new System.Drawing.Point(53, 17);
            this.Exurb.Name = "Exurb";
            this.Exurb.Size = new System.Drawing.Size(139, 20);
            this.Exurb.TabIndex = 1;
            this.Exurb.Text = "Docker Image";
            // 
            // Location
            // 
            this.Location.Location = new System.Drawing.Point(270, 17);
            this.Location.Name = "Location";
            this.Location.Size = new System.Drawing.Size(139, 20);
            this.Location.TabIndex = 3;
            this.Location.Text = "C:\\Proj";
            this.Location.TextChanged += new System.EventHandler(this.textBox2_TextChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(216, 20);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(48, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Location";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // Search_BTN
            // 
            this.Search_BTN.Location = new System.Drawing.Point(703, 20);
            this.Search_BTN.Name = "Search_BTN";
            this.Search_BTN.Size = new System.Drawing.Size(89, 21);
            this.Search_BTN.TabIndex = 6;
            this.Search_BTN.Text = "Search";
            this.Search_BTN.UseVisualStyleBackColor = true;
            this.Search_BTN.Click += new System.EventHandler(this.Search_Click);
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.dataGridView1);
            this.panel1.Location = new System.Drawing.Point(8, 57);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(783, 108);
            this.panel1.TabIndex = 8;
            // 
            // dataGridView1
            // 
            this.dataGridView1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridView1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dataGridView1.Location = new System.Drawing.Point(0, 0);
            this.dataGridView1.Name = "dataGridView1";
            this.dataGridView1.Size = new System.Drawing.Size(783, 108);
            this.dataGridView1.TabIndex = 8;
            this.dataGridView1.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dataGridView1_CellContentClick);
            this.dataGridView1.CellContentDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dataGridView1_CellContentDoubleClick);
            this.dataGridView1.SelectionChanged += new System.EventHandler(this.dataGridView1_SelectionChanged);
            // 
            // richTextBox1
            // 
            this.richTextBox1.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.richTextBox1.Location = new System.Drawing.Point(0, 217);
            this.richTextBox1.Name = "richTextBox1";
            this.richTextBox1.Size = new System.Drawing.Size(800, 452);
            this.richTextBox1.TabIndex = 9;
            this.richTextBox1.Text = "exurb auto populates here";
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(9, 172);
            this.textBox1.Multiline = true;
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(782, 39);
            this.textBox1.TabIndex = 10;
            // 
            // chkbx_PDF
            // 
            this.chkbx_PDF.AutoSize = true;
            this.chkbx_PDF.Location = new System.Drawing.Point(430, 20);
            this.chkbx_PDF.Name = "chkbx_PDF";
            this.chkbx_PDF.Size = new System.Drawing.Size(47, 17);
            this.chkbx_PDF.TabIndex = 11;
            this.chkbx_PDF.Text = "PDF";
            this.chkbx_PDF.UseVisualStyleBackColor = true;
            // 
            // chkbx_DOC
            // 
            this.chkbx_DOC.AutoSize = true;
            this.chkbx_DOC.Checked = true;
            this.chkbx_DOC.CheckState = System.Windows.Forms.CheckState.Checked;
            this.chkbx_DOC.Location = new System.Drawing.Point(483, 20);
            this.chkbx_DOC.Name = "chkbx_DOC";
            this.chkbx_DOC.Size = new System.Drawing.Size(49, 17);
            this.chkbx_DOC.TabIndex = 12;
            this.chkbx_DOC.Text = "DOC";
            this.chkbx_DOC.UseVisualStyleBackColor = true;
            // 
            // chkbx_DOCX
            // 
            this.chkbx_DOCX.AutoSize = true;
            this.chkbx_DOCX.Checked = true;
            this.chkbx_DOCX.CheckState = System.Windows.Forms.CheckState.Checked;
            this.chkbx_DOCX.Location = new System.Drawing.Point(538, 20);
            this.chkbx_DOCX.Name = "chkbx_DOCX";
            this.chkbx_DOCX.Size = new System.Drawing.Size(56, 17);
            this.chkbx_DOCX.TabIndex = 13;
            this.chkbx_DOCX.Text = "DOCX";
            this.chkbx_DOCX.UseVisualStyleBackColor = true;
            // 
            // chkbx_ALL
            // 
            this.chkbx_ALL.AutoSize = true;
            this.chkbx_ALL.Location = new System.Drawing.Point(600, 20);
            this.chkbx_ALL.Name = "chkbx_ALL";
            this.chkbx_ALL.Size = new System.Drawing.Size(37, 17);
            this.chkbx_ALL.TabIndex = 14;
            this.chkbx_ALL.Text = "All";
            this.chkbx_ALL.UseVisualStyleBackColor = true;
            // 
            // btn_Abort
            // 
            this.btn_Abort.BackColor = System.Drawing.Color.Red;
            this.btn_Abort.Enabled = false;
            this.btn_Abort.Location = new System.Drawing.Point(643, 18);
            this.btn_Abort.Name = "btn_Abort";
            this.btn_Abort.Size = new System.Drawing.Size(60, 22);
            this.btn_Abort.TabIndex = 15;
            this.btn_Abort.Text = "Abort";
            this.btn_Abort.UseVisualStyleBackColor = false;
            this.btn_Abort.Click += new System.EventHandler(this.btn_Abort_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(800, 669);
            this.Controls.Add(this.btn_Abort);
            this.Controls.Add(this.chkbx_ALL);
            this.Controls.Add(this.chkbx_DOCX);
            this.Controls.Add(this.chkbx_DOC);
            this.Controls.Add(this.chkbx_PDF);
            this.Controls.Add(this.textBox1);
            this.Controls.Add(this.richTextBox1);
            this.Controls.Add(this.panel1);
            this.Controls.Add(this.Search_BTN);
            this.Controls.Add(this.Location);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.Exurb);
            this.Controls.Add(this.label1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "Form1";
            this.Text = "Form1";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.Form1_FormClosing);
            this.panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox Exurb;
        private System.Windows.Forms.TextBox Location;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button Search_BTN;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.DataGridView dataGridView1;
        private System.Windows.Forms.RichTextBox richTextBox1;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.CheckBox chkbx_PDF;
        private System.Windows.Forms.CheckBox chkbx_DOC;
        private System.Windows.Forms.CheckBox chkbx_DOCX;
        private System.Windows.Forms.CheckBox chkbx_ALL;
        private System.Windows.Forms.Button btn_Abort;
    }
}

