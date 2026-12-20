using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace DoInvoice
{
    /// <summary>
    /// ExcelHandlerクラス
    /// </summary>
    internal class ExcelHandler
    {
        /// <summary>クラス変数</summary>
        private readonly Excel.Application _xAp;

        /// <summary>ボタン判別フラグ</summary>
        internal int _iBtnType = 0;

        /// <summary>
        /// コンストラクタ
        /// </summary>
        internal ExcelHandler()
        {
            //生成
            _xAp = new Excel.Application();
        }

        /// <summary>
        /// 解放処理（デストラクタの代わり）
        /// </summary>
        internal void Dispose()
        {
            //閉じる
            _xAp?.Quit();

            //解放
            if (_xAp != null) { Marshal.ReleaseComObject(_xAp); }
            GC.Collect();
        }

        /// <summary>
        /// データファイル読込
        /// </summary>
        /// <param name="sFileName">データファイルパス</param>
        /// <returns>配列データ</returns>
        internal object[,] ReadExcelData(string sFileName)
        {
            Excel.Workbooks xWbs = null;
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs = null;
            Excel.Range xRg = null;

            try
            {
                //開く
                xWbs = _xAp.Workbooks;
                xWb = xWbs.Open(sFileName);
                xWs = (Excel.Worksheet)xWb.Sheets[1];
                xRg = xWs.get_Range("A1", "K109");

                return (object[,])xRg.get_Value();
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, Program._sFrmTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); }

                return null;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xRg != null) { Marshal.ReleaseComObject(xRg); }
                if (xWs != null) { Marshal.ReleaseComObject(xWs); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                if (xWbs != null) { Marshal.ReleaseComObject(xWbs); }
                GC.Collect();
            }
        }

        /// <summary>
        /// テンプレートに発行元情報を書き込む
        /// </summary>
        /// <param name="oVl">配列データ</param>
        /// <param name="sFileName">テンプレートファイルパス</param>
        /// <returns>true:正常終了、false:異常終了</returns>
        internal void WriteTemplateFrom(object[,] oVl, string sFileName)
        {
            Excel.Workbooks xWbs = null;
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs = null;
            Excel.Range xCells = null;

            try
            {
                //開く
                xWbs = _xAp.Workbooks;
                xWb = xWbs.Open(sFileName);
                xWs = (Excel.Worksheet)xWb.Sheets[1];
                xCells = xWs.Cells;

                //書き出し
                xCells[10, 6] = oVl[2, 3] == null ? string.Empty : oVl[2, 3].ToString();    //領収書発行元社名
                xCells[11, 6] = oVl[3, 3] == null ? string.Empty : oVl[3, 3].ToString();    //領収書発行元郵便番号
                xCells[12, 6] = oVl[4, 3] == null ? string.Empty : oVl[4, 3].ToString();    //領収書発行元所在地
                xCells[13, 6] = oVl[5, 3] == null ? string.Empty : oVl[5, 3].ToString();    //領収書発行元TEL
                xCells[14, 6] = oVl[6, 3] == null ? string.Empty : oVl[6, 3].ToString();    //領収書発行元インボイス登録番号

                //保存
                xWb.Save();
            }
            catch
            {
                throw;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xCells != null) { Marshal.ReleaseComObject(xCells); }
                if (xWs != null) { Marshal.ReleaseComObject(xWs); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                if (xWbs != null) { Marshal.ReleaseComObject(xWbs); }
                GC.Collect();
            }
        }

        /// <summary>
        /// 出力ファイルに宛先情報を書き込む
        /// </summary>
        /// <param name="oVl">配列データ</param>
        /// <param name="iRow">データ行</param>
        /// <param name="sFileName">出力ファイルパス</param>
        /// <returns>true:正常終了、false:異常終了</returns>
        internal bool WriteReports(object[,] oVl, int iRow, string sFileName)
        {
            Excel.Workbooks xWbs = null;
            Excel.Workbook xWb = null;
            Excel.Worksheet xWs = null;
            Excel.Range xCells = null;

            try
            {
                //開く
                xWbs = _xAp.Workbooks;
                xWb = xWbs.Open(sFileName);
                xWs = (Excel.Worksheet)xWb.Sheets[1];
                xCells = xWs.Cells;

                //書き出し
                xCells[3, 2] = oVl[iRow, 2] == null ? string.Empty : oVl[iRow, 2].ToString();    //宛先（法人名等がある場合）
                xCells[4, 2] = oVl[iRow, 3] == null ? string.Empty : oVl[iRow, 3].ToString();    //宛先（必須）
                xCells[3, 8] = oVl[iRow, 4] == null ? string.Empty : oVl[iRow, 4].ToString();    //No.
                xCells[4, 8] = oVl[iRow, 5] == null ? string.Empty : oVl[iRow, 5].ToString();    //発行日
                xCells[6, 4] = oVl[iRow, 6] == null ? string.Empty : oVl[iRow, 6].ToString();    //金額
                xCells[11, 4] = oVl[iRow, 7] == null ? string.Empty : oVl[iRow, 7].ToString();    //税抜金額(10per)
                xCells[12, 4] = oVl[iRow, 8] == null ? string.Empty : oVl[iRow, 8].ToString();    //消費税額(10per)
                xCells[13, 4] = oVl[iRow, 9] == null ? string.Empty : oVl[iRow, 9].ToString();    //税抜金額(8per)
                xCells[14, 4] = oVl[iRow, 10] == null ? string.Empty : oVl[iRow, 10].ToString();    //消費税額(8per)
                xCells[7, 5] = oVl[iRow, 11] == null ? string.Empty : oVl[iRow, 11].ToString();    //但し書き

                //ボタンを判別
                if (this._iBtnType == 1)
                {
                    //印刷
                    xWs.PrintOutEx();
                }
                else
                {
                    //保存（PDF形式）
                    xWs.ExportAsFixedFormat(
                        Excel.XlFixedFormatType.xlTypePDF,
                        Path.ChangeExtension(sFileName, "pdf"),
                        Excel.XlFixedFormatQuality.xlQualityStandard,
                        true,
                        true,
                        Type.Missing,
                        Type.Missing,
                        false,
                        Type.Missing
                    );
                }

                //保存（Excel形式）
                xWb.Save();

                return true;
            }
            catch (Exception ex)
            {
                if (ex.Message != string.Empty) { MessageBox.Show(ex.Message, Program._sFrmTitle, MessageBoxButtons.OK, MessageBoxIcon.Error); }

                return false;
            }
            finally
            {
                //閉じる
                xWb?.Close();

                //解放
                if (xCells != null) { Marshal.ReleaseComObject(xCells); }
                if (xWs != null) { Marshal.ReleaseComObject(xWs); }
                if (xWb != null) { Marshal.ReleaseComObject(xWb); }
                if (xWbs != null) { Marshal.ReleaseComObject(xWbs); }
                GC.Collect();
            }
        }
    }
}
