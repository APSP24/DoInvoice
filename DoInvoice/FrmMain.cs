using System;
using System.Drawing.Printing;
using System.IO;
using System.Windows.Forms;

namespace DoInvoice
{
    /// <summary>
    /// 画面クラス
    /// </summary>
    internal partial class FrmMain : Form
    {
        /// <summary>定数：テンプレートファイルパス</summary>
        private const string C_TEMPLATE = @"\Template.xlsx";

        /// <summary>定数：出力先フォルダパス</summary>
        private const string C_OUT_DIR = @"\Output";

        /// <summary>定数：データファイルのヘッダ行</summary>
        private const int C_ROW_HEADER = 9;

        /// <summary>
        /// コンストラクタ
        /// </summary>
        internal FrmMain()
        {
            InitializeComponent();
        }

        /// <summary>
        /// 画面ロード
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void FrmMain_Load(object sender, EventArgs e)
        {
            try
            {
                //タイトル設定
                this.Text = Program._sFrmTitle;
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのダブルクリックイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                var oFd = new OpenFileDialog
                {
                    InitialDirectory = Environment.CurrentDirectory,
                    Filter = "Excelファイル(*.xlsx*;)|*.xlsx*;",
                    Title = "開くファイルを選択してください"
                };

                //ファイル選択ダイアログ表示、入力欄設定
                if (oFd.ShowDialog() == DialogResult.OK) { this.TxtPath.Text = oFd.FileName; }
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのドラッグアンドドロップイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DragEnter(object sender, DragEventArgs e)
        {
            try
            {
                string[] sFileName = (string[])e.Data.GetData(DataFormats.FileDrop, false);

                this.TxtPath.Text = sFileName[0];
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// データファイルパスのドラッグアンドドロップイベント
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TxtPath_DragDrop(object sender, DragEventArgs e)
        {
            try
            {
                string[] sFileName = (string[])e.Data.GetData(DataFormats.FileDrop, false);

                this.TxtPath.Text = sFileName[0];
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// PDFボタン
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnPdf_Click(object sender, EventArgs e)
        {
            try
            {
                //出力共通処理前チェック
                if (this.CheckInput(0) == false) { throw new Exception(string.Empty); }

                //出力共通処理（PDF出力）
                this.ExecuteOutput(0);

                //完了ダイアログ表示
                MessageBox.Show("一括処理完了！！", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// 印刷ボタン
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                //出力共通処理前チェック
                if (this.CheckInput(1) == false) { throw new Exception(string.Empty); }

                //出力共通処理（印刷）
                this.ExecuteOutput(1);

                //完了ダイアログ表示
                MessageBox.Show("一括処理完了！！", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }

        /// <summary>
        /// 出力共通処理前チェック
        /// </summary>
        /// <param name="iBtnType">0：PDF出力処理、1：印刷処理</param>
        /// <returns></returns>
        private bool CheckInput(int iBtnType)
        {
            //ファイル存在チェック、中断ダイアログ表示、中断
            if (File.Exists(this.TxtPath.Text) == false)
            {
                MessageBox.Show("指定されたファイルがありません。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false;
            }

            //ファイル形式チェック、中断ダイアログ表示、中断
            if (Path.GetExtension(this.TxtPath.Text).IndexOf(".xls") == -1)
            {
                MessageBox.Show("Excelファイルではありません。", this.Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return false;
            }

            //プリンタ情報
            var printerSetting = new PrinterSettings();

            //表示メッセージ
            var sExecType = iBtnType == 1 ? "印刷" : "PDF出力";
            var sMsg = "使用されるプリンタは " + printerSetting.PrinterName + " となっています。" + Environment.NewLine + sExecType + "してよろしいですか？";

            //続行ダイアログ表示、処理中断の場合、中断
            if (MessageBox.Show(sMsg, this.Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No) { return false; }

            //続行
            return true;
        }

        /// <summary>
        /// 出力共通処理
        /// </summary>
        /// <param name="iBtnType">0：PDF出力処理、1：印刷処理</param>
        private void ExecuteOutput(int iBtnType)
        {
            ExcelHandler xHl = null;

            try
            {
                //画面UI無効
                this.Enabled = false;

                //生成
                xHl = new ExcelHandler
                {
                    //押下ボタン判別
                    _iBtnType = iBtnType
                };

                //データ読込（発行元、宛先）
                var oVl = xHl.ReadExcelData(this.TxtPath.Text) ?? throw new Exception("データ読込できません。");

                //テンプレ実体化
                CreateTemplate();

                //発行元情報書き出し
                xHl.WriteTemplateFrom(oVl, Environment.CurrentDirectory + C_TEMPLATE);

                //出力先フォルダ作成（一階層下）
                Directory.CreateDirectory(Environment.CurrentDirectory + C_OUT_DIR);

                //宛先件数分作成
                CreateReports(ref xHl, oVl);

                //テンプレ削除
                File.Delete(Environment.CurrentDirectory + C_TEMPLATE);
            }
            catch
            {
                throw;
            }
            finally
            {
                //解放
                xHl?.Dispose();

                //進捗バー初期化
                this.PrgBar.Value = PrgBar.Minimum;

                //画面UI有効
                this.Enabled = true;
            }
        }

        /// <summary>
        /// 出力ファイルの作成
        /// </summary>
        /// <param name="xHl">ExcelHandlerインスタンス</param>
        /// <param name="oVl">配列データ</param>
        private void CreateReports(ref ExcelHandler xHl, object[,] oVl)
        {
            var sSrc = Environment.CurrentDirectory + C_TEMPLATE;

            PrgBar.Minimum = 0;
            PrgBar.Maximum = 100;
            PrgBar.Value = PrgBar.Minimum;

            //各行
            for (int i = C_ROW_HEADER + 1; i < C_ROW_HEADER + 101; i++)
            {
                //宛先件数分ループ終了判定
                if (oVl[i, 3] != null)
                {
                    //テンプレコピー
                    var fileName = (oVl[i, 2] == null ? string.Empty : oVl[i, 2].ToString() + "_") + oVl[i, 3].ToString();
                    var sDst = Environment.CurrentDirectory + C_OUT_DIR + @"\" + DateTime.Now.ToString("yyyyMMdd_HHmmss_") + fileName + ".xlsx";
                    File.Copy(sSrc, sDst);

                    //書き出し保存
                    if (xHl.WriteReports(oVl, i, sDst) == false) { throw new Exception(string.Empty); }

                    //Excel出力ファイル削除
                    File.Delete(sDst);
                }

                //プログレスバー更新
                this.PrgBar.Value = i - C_ROW_HEADER;
                this.Refresh();

                //Windowsメッセージ処理（応答無し防ぐ用）
                Application.DoEvents();
            }
        }

        /// <summary>
        /// テンプレートファイルの実体化
        /// </summary>
        private void CreateTemplate()
        {
            //リソースデータを取得
            var bDt = Properties.Resources.Template;

            //ファイルを作成して書き込む（ファイルが存在しているときは、上書きする）
            using (var fs = new FileStream(Environment.CurrentDirectory + C_TEMPLATE, FileMode.Create, FileAccess.Write))
            {
                //バイト型配列の内容をすべて書き込む
                fs.Write(bDt, 0, bDt.Length);

                //閉じる
                fs.Close();

                //解放
                fs.Dispose();
            }
        }
    }
}
