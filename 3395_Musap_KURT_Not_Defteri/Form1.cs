using Microsoft.VisualBasic;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing; 
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace _3395_Musap_KURT_Not_Defteri
{
    public partial class Form1 : Form
    {
        int ind;
        string metin = "";
        private bool dosyaDegisti = false;
        public Form1()
        {
            InitializeComponent();
            this.KeyPreview = true; // Ctrl+Z / Ctrl+Y için
            lblZoom.Text = "%100";
            rtbMetin.MouseWheel += rtbMetin_MouseWheel;
        }
        

        PrintDocument printDocument1 = new PrintDocument();
        PrintDialog printDialog1 = new PrintDialog();
        private void rtbMetin_MouseWheel(object sender, MouseEventArgs e)
        {
            if (Control.ModifierKeys == Keys.Control)
            {
                if (e.Delta > 0)
                    rtbMetin.ZoomFactor += 0.1f;
                else
                    rtbMetin.ZoomFactor -= 0.1f;

                if (rtbMetin.ZoomFactor < 0.5f)
                    rtbMetin.ZoomFactor = 0.5f;

                if (rtbMetin.ZoomFactor > 3f)
                    rtbMetin.ZoomFactor = 3f;

                lblZoom.Text = "%" + (rtbMetin.ZoomFactor * 100).ToString("0");
            }
        }



        private void yeniToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Clear(); // metni temizler
        }

        private void açToolStripMenuItem_Click(object sender, EventArgs e)
        {
            openFileDialog1.Filter = "Metin Dosyası (*.txt)|*.txt|Tüm Dosyalar (*.*)|*.*";

            if (openFileDialog1.ShowDialog() == DialogResult.OK)
            {
                rtbMetin.Text = File.ReadAllText(openFileDialog1.FileName);
            }

            if (!string.IsNullOrEmpty(rtbMetin.Text))
            {
                DialogResult dr = MessageBox.Show(
                    "Mevcut metni kaydetmek ister misiniz?",
                    "Yeni",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question
                );

                if (dr == DialogResult.Cancel)
                    return;
                else if (dr == DialogResult.Yes)
                {
                    // Kaydetme fonksiyonunu çağır
                    Kaydet();
                }
            }

            rtbMetin.Clear(); // Temizle
        }
        private void Kaydet()
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            sfd.Title = "Dosyayı Kaydet";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                File.WriteAllText(sfd.FileName, rtbMetin.Text);
            }
        }
        private void kaydetToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            sfd.Title = "Dosyayı Kaydet";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                System.IO.File.WriteAllText(sfd.FileName, rtbMetin.Text);
            }
        }

        private void farklıKaydetToolStripMenuItem_Click(object sender, EventArgs e)
        {
            saveFileDialog1.Filter = "Metin Dosyası (*.txt)|*.txt";

            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {
                File.WriteAllText(saveFileDialog1.FileName, rtbMetin.Text);
            }
        }

        private void çıkışToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Application.Exit();

        }

        private void kesToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbMetin.SelectionLength > 0)
            {
                kesToolStripMenuItem1.Enabled = false;
            }
            else
            {
                kesToolStripMenuItem1.Enabled = true;
                rtbMetin.Copy();
                rtbMetin.SelectedText = "";
            }
        }

        private void kopyalaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (rtbMetin.SelectedText.Length > 0)
            {
                rtbMetin.Copy();
            }
        }

        private void yapıştırToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (Clipboard.ContainsText())
            {
                rtbMetin.Paste();
            }
        }

        private void tümünüSeçToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectAll();
        }

        private void yazıTipiToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (fontDialog1.ShowDialog() == DialogResult.OK)
            {
                rtbMetin.Font = fontDialog1.Font;
            }
        }

        private void rtbMetin_SelectionChanged(object sender, EventArgs e)
        {
            bool seciliMi = rtbMetin.SelectedText.Length > 0;

            kesToolStripMenuItem.Enabled = seciliMi;
            kopyalaToolStripMenuItem.Enabled = seciliMi;
            bingİleToolStripMenuItem.Enabled = seciliMi;

            int satir = rtbMetin.GetLineFromCharIndex(rtbMetin.SelectionStart);
            int sutun = rtbMetin.SelectionStart - rtbMetin.GetFirstCharIndexOfCurrentLine();

            lblPosition.Text = "Satır: " + (satir + 1) + ", Sütun: " + (sutun + 1);
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            // Default tema
            this.BackColor = Color.White;
            rtbMetin.BackColor = Color.White;
            rtbMetin.ForeColor = Color.Black;

            // Araç çubuğu varsayılan olarak görünür
            menuStrip1.Visible = true;

            statusStrip1.Dock = DockStyle.None; // Dock kapat
            statusStrip1.Location = new Point(
                this.ClientSize.Width - statusStrip1.Width,
                this.ClientSize.Height - statusStrip1.Height
            );
            statusStrip1.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
        }

        private void kesToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (rtbMetin.SelectionLength > 0)
            {
                kesToolStripMenuItem1.Enabled = false;
            }
            else
            {
                kesToolStripMenuItem1.Enabled = true;
                rtbMetin.Copy();
                rtbMetin.SelectedText = "";
            }
        }

        private void kopyalaToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (rtbMetin.SelectedText.Length > 0)
                rtbMetin.Copy();
        }

        private void yapıştırToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            if (Clipboard.ContainsText())
                rtbMetin.Paste();
        }

        private void tümünüSeçToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectAll();
        }

        private void karanlıkModToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.BackColor = Color.FromArgb(30, 30, 30);    // Koyu gri
            rtbMetin.BackColor = Color.FromArgb(45, 45, 45);
            rtbMetin.ForeColor = Color.White;
        }

        private void açıkModToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.BackColor = Color.White;         // Form arkaplanı
            rtbMetin.BackColor = Color.White;     // TextBox arkaplanı
            rtbMetin.ForeColor = Color.Black;     // Yazı rengi
        }

        private void bulToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string aranacak = Microsoft.VisualBasic.Interaction.InputBox("Aranacak kelimeyi gir:");

            int index = rtbMetin.Text.IndexOf(aranacak);

            if (index >= 0)
            {
                rtbMetin.Select(index, aranacak.Length);
                rtbMetin.Focus();
            }
            else
            {
                MessageBox.Show("Kelime bulunamadı.");
            }
        }

    

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            // Eğer metin değiştiyse uyar
            if (rtbMetin.Modified) // RichTextBox değişiklik yaptıysa
            {
                DialogResult result = MessageBox.Show(
                    "Kaydedilmemiş değişiklikler var. Kaydetmeden çıkmak istiyor musunuz?",
                    "Uyarı",
                    MessageBoxButtons.YesNoCancel,  // Evet, Hayır, İptal
                    MessageBoxIcon.Warning          // Sarı uyarı ikonu
                );

                if (result == DialogResult.Yes)
                {
                    // Evet → kaydetmeden çık
                    // e.Cancel = false; otomatik çıkacak
                }
                else if (result == DialogResult.No)
                {
                    // Hayır → kaydet
                    Kaydet(); // Kaydetme fonksiyonunu kendin yaz
                }
                else
                {
                    // İptal → çıkışı durdur
                    e.Cancel = true;
                }
            }

        }

        private void otomatikSatırKaydırToolStripMenuItem(object sender, EventArgs e)
        {
            rtbMetin.SelectionStart = 0;
            rtbMetin.SelectionLength = 0;
            rtbMetin.ScrollToCaret();
        }

        private void btnKaydet_Click(object sender, EventArgs e)
        {
            kaydetToolStripMenuItem_Click(sender, e); // Kaydet
            pnlUyari.Visible = false; // Paneli gizle
            dosyaDegisti = false;
            this.Close(); // Formu kapat
        }

        private void btnKaydetme_Click(object sender, EventArgs e)
        {
            pnlUyari.Visible = false;
            dosyaDegisti = false;
            this.Close(); // Formu kaydetmeden kapat
        }

        private void btnIptal_Click(object sender, EventArgs e)
        {
            pnlUyari.Visible = false; // Paneli gizle
        }

        private void rtbMetin_TextChanged(object sender, EventArgs e)
        {
             dosyaDegisti = true; // Metin değişti
        }

        private void yeniPencereToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(rtbMetin.Text))
            {
                DialogResult dr = MessageBox.Show(
                    "Mevcut metni kaydetmek ister misiniz?",
                    "Yeni",
                    MessageBoxButtons.YesNoCancel,
                    MessageBoxIcon.Question
                );

                if (dr == DialogResult.Cancel)
                    return;
                else if (dr == DialogResult.Yes)
                {
                    Kaydet(); // Burada artık hata vermemeli
                }
            }

            rtbMetin.Clear();
        }
        

        private void yazdırToolStripMenuItem_Click(object sender, EventArgs e)
        {
            printDialog1.Document = printDocument1; // Hangi belgeyi yazdıracağımızı ayarla

            if (printDialog1.ShowDialog() == DialogResult.OK)
            {
                printDocument1.Print(); // Yazdırmayı başlat
            }
        }

        private void printDocument2_PrintPage(object sender, PrintPageEventArgs e)
        {
           
        }

        private void hakkindaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MessageBox.Show(
                 "Bu Not Defteri projesi Musap Kurt tarafından hazırlanmıştır.\n\nVersiyon: 1.0",
                 "Hakkında",
                 MessageBoxButtons.OK,
                 MessageBoxIcon.Information
             );
        }

     

        private void küçükToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Font = new Font(rtbMetin.Font.FontFamily, 10);
        }

        private void ortaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Font = new Font(rtbMetin.Font.FontFamily, 14);
        }

        private void büyükToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Font = new Font(rtbMetin.Font.FontFamily, 18);
        }

        private void YeniPencere_Click(object sender, EventArgs e)
        {
            Form1 yeniForm = new Form1();
            yeniForm.Show();
        }

        private void açıkTemaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.BackColor = Color.White;
            rtbMetin.BackColor = Color.White;
            rtbMetin.ForeColor = Color.Black;
        }

        private void koyuTemaToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.BackColor = Color.FromArgb(30, 30, 30);
            rtbMetin.BackColor = Color.FromArgb(45, 45, 45);
            rtbMetin.ForeColor = Color.White;
        }

        private void Form1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.Z) // Ctrl+Z
            {
                if (rtbMetin.CanUndo)
                    rtbMetin.Undo();
                e.Handled = true;
            }
            else if (e.Control && e.KeyCode == Keys.Y) // Ctrl+Y
            {
                if (rtbMetin.CanRedo)
                    rtbMetin.Redo();
                e.Handled = true;
            }
        }

        private void kesToolStripMenuItem3_Click(object sender, EventArgs e)
        {
            if (rtbMetin.SelectionLength > 0)
            {
                kesToolStripMenuItem1.Enabled = false;
            }
            else
            {
                kesToolStripMenuItem1.Enabled = true;
                rtbMetin.Cut();
            }
        }

        private void kopyalaToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            rtbMetin.Copy();
        }

        private void yapıştırToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            rtbMetin.Paste();
        }

        private void silToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectedText = "";
        }

        private void tümünüSeçToolStripMenuItem2_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectAll();
        }

        private void bingİleToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string secilen = rtbMetin.SelectedText;
            if (!string.IsNullOrEmpty(secilen))
            {
                string url = "https://www.bing.com/search?q=" + Uri.EscapeDataString(secilen);
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = url,
                    UseShellExecute = true
                }
                );
            }
        }

        private void tümünüSeçToolStripMenuItem3_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectAll();
        }

        private void geriAlToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Undo();
        }

        private void silToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            rtbMetin.SelectedText = "";
        }

        private void değiştirToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // Seçili metin var mı kontrol et
            if (rtbMetin.SelectionLength > 0)
            {
                // Kullanıcıdan yeni metni al
                string yeniMetin = Interaction.InputBox(
                    "Seçili metni ne ile değiştirmek istersiniz?",
                    "Metin Değiştir",
                    rtbMetin.SelectedText // varsayılan olarak seçili metni göster
                );

                // Eğer kullanıcı boş bırakmamışsa değiştir
                if (!string.IsNullOrEmpty(yeniMetin))
                {
                    rtbMetin.SelectedText = yeniMetin;
                }
            }
            else
            {
                MessageBox.Show("Lütfen değiştirmek için bir metin seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void menuStrip2_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void statusStrip1_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void yakınlaştırToolStripMenuItem_Click(object sender, EventArgs e)
        {
            
        }

        private void yazdırToolStripMenuItem_Click_1(object sender, EventArgs e)
        {
            PrintDialog pd = new PrintDialog();
            DialogResult cevap = pd.ShowDialog();
            if(cevap == DialogResult.OK)
            {
                printDocument2.Print();
            }
        }

        private void printDocument2_PrintPage_1(object sender, PrintPageEventArgs e)
        {
            e.Graphics.DrawString(rtbMetin.Text, rtbMetin.Font,
                Brushes.Black, new Point(100, 100));
        }

        private void gitToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string input = Interaction.InputBox("Satır giriniz:");
            if (int.TryParse(input, out int satirNo))
            {
                if (satirNo > 0 && satirNo <= rtbMetin.Lines.Length)
                {
                    int index = rtbMetin.GetFirstCharIndexFromLine(satirNo - 1);

                    if (index >= 0)
                    {
                        rtbMetin.Focus();
                        rtbMetin.SelectionStart = index;
                        rtbMetin.SelectionLength = 0;
                        rtbMetin.ScrollToCaret();
                    }
                }
                else
                {
                    MessageBox.Show("Geçersiz satır numarası!");
                }
            }
            else
            {
                MessageBox.Show("Lütfen geçerli bir sayı giriniz!");
            }
        }

        private void yakınlaştırToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            rtbMetin.ZoomFactor += 0.1f;
        }

        private void uzaklaştırToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.ZoomFactor -= 0.1f;
        }

        private void tarihSaatToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string tarih = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
            rtbMetin.AppendText(tarih);
        }

        private void sayfaYapısıToolStripMenuItem_Click(object sender, EventArgs e)
        {
            PageSetupDialog psd = new PageSetupDialog();
            System.Drawing.Printing.PrintDocument pd = new System.Drawing.Printing.PrintDocument();
            psd.Document = pd;
            psd.ShowDialog();
        }

        private void varsayılanToolStripMenuItem_Click(object sender, EventArgs e)
        {
            rtbMetin.Font = new Font("Microsoft Sans Serif", 8f, FontStyle.Regular);
        }

        private void sonrakiniBulToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = rtbMetin.Text.IndexOf(metin, ind + 1);
            if (index > -1)
            {
                rtbMetin.Select(index, metin.Length);
                ind = index;
            }
            else
            {
                MessageBox.Show(metin + "aranan ifade daha sonraki konumda bulunamadı.");
            }
        }

        private void öncekiniBulToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int index = rtbMetin.Text.LastIndexOf(metin, ind);
            if (index > -1)
            {
                rtbMetin.Select(index, metin.Length);
                ind = index;
            }
            else
            {
                MessageBox.Show(metin + " aranan ifade daha önceki konumda bulunamadı.");
            }
        }

        private void yardımıGörüntüleToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Not Defteri Uygulaması v1.0\nBu uygulama C# Windows Forms kullanılarak geliştirilmiştir.\nTüm hakları saklıdır.",
        "Yardım - Hakkında", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void geriBildirimGönderToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string url = "https://github.com/musapkurt25";
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
            {
                FileName = url,
                UseShellExecute = true
            });
        }
    }
}
