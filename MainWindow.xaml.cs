using CSVHewader.Properties;
using SNL;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Path = System.IO.Path;
using TextBox = System.Windows.Controls.TextBox;

namespace CSVHewader
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
#if DEBUG
        public bool bDebug = true;
#else
		public bool bDebug = false;
#endif
        public SNL.CSN_Asm Info = null;
        public SNL.CSN_Security security = null;
        public int RenderTier = 0;
        public string sDir;
        public string[] sa1 = null;
        public string[] sa2 = null;
        public string path1 = null;
        public string path2 = null;
        public MainWindow()
        {
            InitializeComponent();
        }
        //================================================================
        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            Info = new CSN_Asm(Assembly.GetExecutingAssembly());
            security = new CSN_Security();
            sDir = security.sExeDirectory;
            //           MessageBox.Show("After Info and security");
            bool b = security.isAdministrator; string st;
            RenderTier = (RenderCapability.Tier >> 16);

            this.FontWeight = FontWeights.Bold;
            this.FontStyle = FontStyles.Italic;

            st = Info.sTitle + " ver " + Info.sVersion + ", for " + security.sUser +
                ", Render Tier " + RenderTier.ToString("D")
                + ", " + (Info.Is64 ? "64" : "32") + "-bit "
                + (bDebug ? " -Debug-" : "-Release-");
            this.Title = st;

            SetupPrinterCB();

            path1 = Settings.Default.sa1;
            path2 = Settings.Default.sa2;
            if (File.Exists(path1)) sa1 = Readsa(sa1, path1);
            if (File.Exists(path2)) sa2 = Readsa(sa2, path2);

            double wd = SBR.RenderSize.Width;
            int ix, nc = SBR.Items.Count;
            for (ix = 0; ix < nc; ix++)
            {
                TextBox t = (TextBox)SBR.Items[ix];
                if (t is null) continue;
                t.Width = wd / nc;
                t.TextAlignment = TextAlignment.Left;
                t.FontFamily = new System.Windows.Media.FontFamily("Times New Roman");
                t.FontWeight = FontWeights.Bold;
            }
            Display();
        }
        //================================================================
        private void Display()
        {
            File1TB.Text = (File.Exists(path1)) ? path1 : "no file";
            File2TB.Text = (File.Exists(path2)) ? path2 : "no file";
        }
        //================================================================
        private void OnQuit(object sender, RoutedEventArgs e)
        {
            if (Path.Exists(path1)) Settings.Default.sa1 = path1;
            if (Path.Exists(path2)) Settings.Default.sa2 = path2;
            Settings.Default.Save();
            Close();
        }
        //================================================================
        private void OnReadCSV(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.AddExtension = true;
            dlg.SelectReadOnly = true;
            dlg.Filter = "CSV file(*.csv)|*.csv|Any File(*.*)|*.*";
            dlg.FileName = "*.csv";
            if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
            string path = dlg.FileName;
            string[] sv = GetVec(path);
            string dir = Path.GetDirectoryName(path);
            string fns = Path.GetFileNameWithoutExtension(path) + ".txt";
            string fn = dir + '\\' + fns;
            if (sa1 is null) { sa1 = Readsa(sa1, path); path1 = path; }
            else { sa2 = Readsa(sa2, path); path2 = path; }
            Display();
        }
        //=====================================================================
        private string[] Readsa(string[] sa, string path)
        {
            FileStream fs = null; StreamReader sr = null;
            string st;
            fs = new FileStream(path, FileMode.Open, FileAccess.Read);
            sr = new StreamReader(fs);
            while ((st = sr.ReadLine()) != null)
            {
                sa = CSNUtil.CSVSplit(st, ',');
                if (sa[1].Length > 0) break;

            }
            return sa;
        }
        //=================================================================
        private string[] GetVec(string path)
        {
            FileStream fs = null; StreamReader sr = null;
            string st, sm; string[] sa = null;
            try
            {
                fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                sr = new StreamReader(fs);
                do
                {
                    if ((st = sr.ReadLine()) == null) return null;
                    sa = CSNUtil.CSVSplit(st, ',');
                    if (sa[1].Length > 0) break;
                } while (true);

                sa = CSVector(st);
            }
            catch (Exception ex)
            {
                sm = "Error while reading file:\n" + path +
                    "\nError: " + ex.Message;
                System.Windows.MessageBox.Show(sm);
                return null;
            }
            finally
            {

            }
            return sa;
        }

        //============================================================
        private string[] CSVector(string s)
        {
            string ss; int ix = 0;
            string[] sa = CSNUtil.CSVSplit(s, ',');
            string[] csv = new string[sa.Length];
            for (ix = 0; ix < sa.Length; ix++)
            {
                ss = '[' + ix.ToString() + "]" + sa[ix];
                csv[ix] = ss;
            }
            return csv;
        }
    }
}