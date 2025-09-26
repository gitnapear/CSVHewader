
using SNL;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Interop;
using System.Windows.Media;
using static System.Net.Mime.MediaTypeNames;
using Brush = System.Drawing.Brush;
using Brushes = System.Drawing.Brushes;
using Color = System.Drawing.Color;
using Font = System.Drawing.Font;
using FontStyle = System.Drawing.FontStyle;
using Pen = System.Drawing.Pen;
using Point = System.Drawing.Point;
using PrintDialog = System.Windows.Forms.PrintDialog;
using SD = System.Drawing;

namespace CSVHewader
{

    //////////////////////////////////////////////////////////////////////
    public partial class MainWindow : Window
    {
        private uint pageno = 0;
        private int ixItem = 0;
        private PrinterSettings PS = null;
        private PrintDocument PD = null;
        public bool bPreview = false;
        public bool bTotals = false;
        public bool bAmount = false;
        private StringFormat sfl;
        private StringFormat sfc;
        private StringFormat sfr;
        private string sFF = "Courier New";
        private string sVF = "Times New Roman";
        private string sMMYY = string.Empty;

        private System.Drawing.FontStyle fsreg = System.Drawing.FontStyle.Regular;
        private System.Drawing.FontStyle fsb = System.Drawing.FontStyle.Bold;
        private System.Drawing.FontStyle fsi = System.Drawing.FontStyle.Italic;
        //================================================================
        public void InitializePrint()
        {
            sfl = new StringFormat(StringFormatFlags.FitBlackBox);
            sfl.LineAlignment = StringAlignment.Center;
            sfc = new StringFormat(sfl);
            sfc.Alignment = StringAlignment.Center;
            sfr = new StringFormat(sfc);
            sfr.Alignment = StringAlignment.Far;
            sfl.LineAlignment = StringAlignment.Near;
            sfl.Alignment = StringAlignment.Near;
            sfr.LineAlignment = StringAlignment.Near;
            sfr.Alignment = StringAlignment.Far;
            sfc.Alignment = StringAlignment.Center;
            sfc.LineAlignment = StringAlignment.Near;
        }
        //================================================================
        private void SetupPrinterCB()
        {
            string sdp, st; int ix, np, i = -1;
            PrintDialog dlg = new PrintDialog();
            PS = dlg.PrinterSettings;
            PD = new PrintDocument();
            sdp = dlg.PrinterSettings.PrinterName;

            PrintersCB.BeginInit();
            PrintersCB.Items.Clear();
            np = PrinterSettings.InstalledPrinters.Count;

            for (i = 0, ix = 0; ix < np; ix++)
            {
                st = PrinterSettings.InstalledPrinters[ix];
                PrintersCB.Items.Add(st);
                if (sdp == st) i = ix;
            }
            if (i >= 0) PrintersCB.SelectedIndex = i;
            PrintersCB.EndInit();

            InitializePrint();
            dlg.Dispose();
        }
        //===================================================================
        private void OnPrinterSetup(object sender, RoutedEventArgs e)
        {
#pragma warning disable CS0168 // The variable 'sp' is declared but never used
            string sp, sPrinter = PrintersCB.SelectedItem.ToString();
#pragma warning restore CS0168 // The variable 'sp' is declared but never used
            if (PS is null) return;
            if (!PS.IsValid)
            {
                System.Windows.MessageBox.Show(PS.PrinterName + " not a valid printer.");
                return;
            }
            WindowInteropHelper helper = new WindowInteropHelper(this);
            if (helper is null) return;
            CSN_Printing.OpenPrinterPropertiesDialog(PS, helper.Handle);
        }
        //==================================================================
        private void OnChangePrinter(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            ChangePrinter((string)PrintersCB.SelectedItem);
        }
        //================================================================
        public void ChangePrinter(string sname)
        {
            PS.PrinterName = sname;
        }
        //================================================================
        private PrintPreviewDialog SetupToPrint(bool bLandscape, string DocName)
        {
            PrintPreviewDialog dlg = new PrintPreviewDialog();
            PrintDocument doc = new PrintDocument();
            doc.DocumentName = DocName;
            PS.DefaultPageSettings.Landscape = bLandscape;
            doc.PrinterSettings = PS;
            dlg.Document = doc;

            System.Windows.Forms.Form form = dlg.FindForm();
            form.WindowState = FormWindowState.Maximized;
            form.Text = "To print on " + PS.PrinterName + " click on printer icon on far left.";
            form.FormBorderStyle = FormBorderStyle.FixedDialog;
            form.MaximizeBox = false;

            dlg.ShowIcon = false;
            dlg.UseAntiAlias = true;
            ixItem = 0;
            pageno = 0;
            return dlg;
        }
        //==============================================================
        private void OnPrePrtComparison(object sender, RoutedEventArgs e)
        {
            if (sa1 is null && sa2 is null) return;

            PrintPreviewDialog dlg = SetupToPrint(false, "Comparison Worksheet");
            PrintDocument doc = dlg.Document;
            doc.PrintPage += new PrintPageEventHandler(PrintComparison);
            System.Windows.Forms.DialogResult dr = dlg.ShowDialog();
            ixItem = 0;
            pageno = 0;
            doc.Dispose();
            dlg.Dispose();
        }
        //==============================================================
        private void PrintComparison(object sender, PrintPageEventArgs e)
        {
            PrintDocument Doc = sender as PrintDocument;
            bPreview = Doc.PrintController.IsPreview;
            InitializePrint();
            Graphics g = e.Graphics; float em, x, y; int ix; string st, s1, s2;
            RectangleF R = e.MarginBounds;
            SizeF hm = new SizeF(e.PageSettings.HardMarginX, e.PageSettings.HardMarginY);
            if (!bPreview) { R.X -= hm.Width; R.Y -= hm.Height; }
            Rectangle rA = new Rectangle((int)R.X, (int)R.Y, (int)R.Width, (int)R.Height);

            SD.FontStyle fsb = SD.FontStyle.Bold;
            SD.FontStyle fsi = SD.FontStyle.Italic;
            SD.FontStyle fsbi = fsb & fsi;
            em = (float)rA.Width / 55.0f;
            Font ft = null;
            Font font = new("Times New Roman", em, fsb, GraphicsUnit.Pixel);
            Font fonti = new(font.FontFamily, em * 0.7f, fsbi, GraphicsUnit.Pixel);

            Brush br = null;
            SolidBrush brb = new SolidBrush(Color.Black);
            SolidBrush brr = new SolidBrush(Color.DarkRed);
            //compute columns
            string[] sHeader = { "file #1","#", "file #2" };
            float[] colwdpc = { 0.47f, 0.06f, 0 };
            float[] colwd = GetColVector(rA.Width, colwdpc);
            Pen p1 = new Pen(Color.Black, 0.5f);
            y = DrawHeader(g, rA, font, p1, Brushes.Black, colwd, sHeader);
            x = rA.Left;
            g.DrawLine(p1, rA.Left, y, rA.Right, y);

            while (y < rA.Bottom - font.Height && ixItem < sa1.Length)
            {
                x = rA.Left; ix = 0;
                s1 = (sa1 is null) ? "no file" : sa1[ixItem];
                s2 = (sa2 is null) ? "no file" : sa2[ixItem];

                ft = (s1 == s2) ? font : font;
                br = (s1 == s2) ? brb : brr;
                g.DrawString(s1, ft, br, x, y, sfl); x += colwd[ix++];
                g.DrawString(ixItem.ToString("n0"), ft, Brushes.Black, x + colwd[ix]/2, y, sfc); x += colwd[ix++];
                g.DrawString(s2, ft, br, x + colwd[ix], y, sfr); x += colwd[ix++];
                y += font.Height;
                g.DrawLine(p1, rA.Left, y, rA.Right, y);
                ixItem += 1;
            }
            string ss = "Header comparison";
            st = Path.GetFileName(path1) + " vs " + Path.GetFileName(path2);
            PrtHdrFtr(g, rA, hm, ss, st, 0);
            e.HasMorePages = (ixItem < sa1.Length);
            p1.Dispose();
            fonti.Dispose();
            font.Dispose();
            if (!e.HasMorePages) ixItem = 0;
        }

        //...............................................................
        public static string DTG(DateTime dt)
        {
            string st = (dt.Year % 100).ToString("00")
                + '.' + dt.Month.ToString("00")
                + '.' + dt.Day.ToString("00")
                + '.' + dt.Hour.ToString("00")
                + '.' + dt.Minute.ToString("00")
                + '.' + dt.Second.ToString("00");
            return st;
        }
        //======================================================================
        private void PrtHdrFtr(Graphics g, System.Drawing.Rectangle rA, SizeF hm,
        string sTitle, string subtitle, uint pgno)
        {//header
            string st, sn; PointF cp; SizeF cwd; float dh, x, y;
            const float ppi = 96; char cpy = (char)169;

            System.Windows.Media.ImageSource sgycicon = this.Icon;

            //compute height of font for title
            System.Drawing.FontStyle fs = System.Drawing.FontStyle.Bold;
            System.Drawing.FontStyle fsi = fs | System.Drawing.FontStyle.Italic;
            dh = rA.Y / 4;                  //available print height (assume 1" at top)
            if (dh <= 0) return;                        //safety check
            if (hm.Width < 11) { hm.Width = 11; hm.Height = 11; }

            float raw = rA.Width / 100.0f, wdf;
            cwd = new SizeF(dh * 1.78f / 3.0f, dh * 0.75f);
            Font font = new Font(sVF, cwd.Height, fs, GraphicsUnit.Pixel);
            SizeF szz = g.MeasureString(sTitle, font); //assume 96 pixels/inch
            wdf = szz.Width / ppi;
            if (wdf > raw)
            {
                do
                {
                    float oldsize = font.Size;
                    font = new Font(sVF, font.Size * 0.9f, fs, GraphicsUnit.Pixel);
                    float newsize = font.Size;
                } while ((g.MeasureString(sTitle, font).Width / ppi) > raw);
            }

            y = dh;
            //draw title
            Rectangle rTitle = new Rectangle(rA.Left, (int)(hm.Height), 3 * rA.Width / 4, (int)(y));
            x = (rA.Width - rTitle.Width) / 2;
            rTitle.X = rA.Left + (int)x;
            System.Drawing.Image imp = Properties.Resources.SGYCTitle;
            g.DrawImage(imp, rTitle);

            y = 1.5f * hm.Height + dh;
            cp = new PointF((float)(rA.Left + rA.Width / 2), y);            //midpoint
            Font fonti = new Font(font.FontFamily, font.Height * 0.75f, fsi, GraphicsUnit.Pixel);

            SolidBrush blkBrush = new SolidBrush(Color.Black);
            Pen blkpen = new Pen(Color.Black); blkpen.Width = 1;    //create pen
            StringFormat sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;

            //draw header
            g.DrawString(sTitle, font, blkBrush, cp, sf); cp.Y += dh;
            g.DrawString(subtitle, font, blkBrush, cp, sf); cp.Y += font.Height;
            fonti.Dispose();
            font.Dispose();

            //create new font for footer
            Font bfont = new Font(font.FontFamily, cwd.Height * 0.9f, fs, GraphicsUnit.Pixel);
            Font smlfont = new Font(font.FontFamily, bfont.Height / 2, fs, GraphicsUnit.Pixel);

            //draw footer
            sn = DateTime.Now.ToLongDateString();
            if (pgno > 0) { st = " page " + pgno.ToString(); sn += st; }
            cp.Y = rA.Bottom;
            g.DrawString(sn, smlfont, blkBrush, cp, sf);
            sfl.LineAlignment = StringAlignment.Near;
            sfr.LineAlignment = StringAlignment.Near;
            g.DrawString(cpy + Info.sCopyright, smlfont, blkBrush, rA.Left, rA.Bottom, sfl);
            st = Info.sTitle + ", version:" + Info.sVersion;
            g.DrawString(st, smlfont, blkBrush, rA.Right, rA.Bottom, sfr);

            //draw border
            blkpen.Width = 1;
            g.DrawRectangle(blkpen, rA);

            //draw SGYC logo in corner
            int iwd = 100, iht = 80;
            float dx = rA.Left - hm.Width, dy = rA.Top - hm.Height;
            x = hm.Width + dx / 2 - iwd / 2;
            y = hm.Height + dy / 2 - iht / 2;
            Rectangle rIC = new Rectangle((int)(x), (int)y, iwd, iht);
            // draw pennent
            imp = Properties.Resources.SGYCBurgee;
            g.DrawImage(imp, rIC);

            // Create Point for upper-left corner of image.
            Point ulCorner = new Point(100, 100);
            imp = Properties.Resources.SGYCPennentflatLatLon;
            //place SGYC flags at bottom
            iwd = 600; iht = 25;
            x = rA.Left + rA.Width / 2 - iwd / 2;
            y = rA.Bottom + iht;
            rIC = new Rectangle((int)(x), (int)y, iwd, iht);
            g.DrawImage(imp, rIC);

            smlfont.Dispose();
            bfont.Dispose();
            sf.Dispose();
            blkBrush.Dispose();
            blkpen.Dispose();
            font.Dispose();
        }
        //................................................................
        private static float DrawHeader(Graphics g, RectangleF rA, Font font, Pen p1, Brush black, float[] colwd, string[] sHeader)
        {
            float x, y; int ix; StringFormat sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;
            //draw vertical lines
            x = rA.Left;
            y = rA.Top;
            for (ix = 0; ix < colwd.Length; ix++)
            {
                g.DrawLine(p1, x + colwd[ix], rA.Top, x + colwd[ix], rA.Bottom); x += colwd[ix];
            }
            //draw header
            for (x = rA.Left, ix = 0; ix < colwd.Length; ix++)
            {
                g.DrawString(sHeader[ix], font, Brushes.Black, x + colwd[ix] / 2, y, sf); x += colwd[ix];
            }
            y += font.Height;
            g.DrawLine(p1, rA.Left, y, rA.Right, y);
            return y;

        }
        //......................................................................
        private static float[] GetColVector(float width, float[] pcv)
        {
            float sum = 0; int i;
            float[] v = new float[pcv.Length];
            for (i = 0; i < pcv.Length - 1; i++)
            {
                v[i] = pcv[i] * width;
                sum += v[i];
            }
            v[i] = width - sum; //last element is remaining width
            return v;
        }
    }
}