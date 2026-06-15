using MetroSet_UI.Forms;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing.Text;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;

namespace ProfitLossReportByDate
{
    public partial class FormReportByDate : MetroSetForm
    {
        string fontFilePath = @"\\192.168.2.3\mfood\Add_on\Program\Fonts\Serithai-Regular.ttf";
        SqlConnection conn = new SqlConnection(DBConnect.strConn);

        string strWhere = null;

        List<string> arrayData = new List<string>();
        List<string> arrayDate = new List<string>();
        List<string> arrayCount = new List<string>();
        List<string> arrayHeader = new List<string>();

        //-- วันที่ที่กำหนด
        string dateStart = "";
        string dateEnd = "";

        DataSet ds_Work;
        DataSet ds_rm;
        DataSet ds_in_out;

        public FormReportByDate()
        {

            InitializeComponent();

        }

        //-- 01 . โหลด หน้าแรก
        private void FormReportByDate_Load(object sender, EventArgs e)
        {

            string fontNameToCheck = "Serithai"; // Replace with the font name you want to check
            InstalledFontCollection installedFontCollection = new InstalledFontCollection();
            var fontFamilies = installedFontCollection.Families;

            bool isFontInstalled = fontFamilies.Any(f => f.Name.Equals(fontNameToCheck, StringComparison.OrdinalIgnoreCase));

            if (isFontInstalled)
            {

                Console.WriteLine($"{fontNameToCheck} is installed.");

                dtpStart.Value = DateTime.Today.AddMonths(-1);
                dtpEnd.Value = DateTime.Today;

                lblPrice.Visible = false;
                txtPrice.Visible = false;

                selectDataWork();

            }
            else
            {

                Console.WriteLine($"{fontNameToCheck} is not installed.");

                DialogResult dialogResult = MessageBox.Show("กรุณาติดตั้ง Font ใช้งาน !!!", "Installed Font", MessageBoxButtons.YesNo);
                if (dialogResult == DialogResult.Yes)
                {

                    Process process = new Process();
                    System.Diagnostics.Process.Start(fontFilePath);
                    Application.Exit();

                }
                else if (dialogResult == DialogResult.No)
                {

                    Application.Exit();

                }

            }

        }

        //-- 02 . ปุ่ม Import Data master เพื่อเข้า Database
        private void btnImport_Click(object sender, EventArgs e)
        {

            Process.Start(@"\\192.168.2.3\mfood\Add_on\Program\ImportData2Sql\ImportData2Sql\bin\Debug\ImportData2Sql.exe");

        }

        //-- 03 . ปุ่ม Export เพื่อออกเป็น Excael 
        private void btnExport_Click(object sender, EventArgs e)
        {

            DateTime s = DateTime.Now; // Or whatever
            string strTime = s.ToString("yyyyMMddHHmm");
            ExportToExcel(dgv1, "Profit - Loss " + strTime);
            lblPoss.Text = "Export Success";

        }


        //-- Export Data จาก dgv1 เป็น Excal
        public void ExportToExcel(DataGridView gridviewID, string excelFilename)
        {

            FolderBrowserDialog folderDlg = new FolderBrowserDialog();
            folderDlg.ShowNewFolderButton = true;
            DialogResult result = folderDlg.ShowDialog();

            if (result == DialogResult.OK)
            {

                Debug.WriteLine(folderDlg.SelectedPath);

                Microsoft.Office.Interop.Excel.Application objexcelapp = new Microsoft.Office.Interop.Excel.Application();
                objexcelapp.Application.Workbooks.Add(Type.Missing);
                objexcelapp.Columns.ColumnWidth = 25;

                for (int i = 2; i <= gridviewID.Columns.Count - 4; i++)
                {
                    objexcelapp.Cells[1, i] = gridviewID.Columns[i - 1].HeaderText;
                    objexcelapp.Cells[1, i].Interior.Color = Color.Wheat;
                    objexcelapp.Cells[1, i].Font.Size = 10;
                    objexcelapp.Cells[1, i].Font.Bold = true;

                }

                // For storing Each row And column value To excel sheet
                for (int i = 0; i <= gridviewID.Rows.Count - 1; i++)
                {

                    for (int j = 1; j <= gridviewID.Columns.Count - 5; j++)
                    {

                        if (gridviewID.Rows[i].Cells[j].Value == null) { continue; }

                        if (gridviewID.Rows[i].Cells[arrayHeader.IndexOf("Selling price (THB)")].Value.ToString() == "")
                        {

                            objexcelapp.Cells[i + 2, j + 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightYellow);
                            objexcelapp.Cells[i + 2, j + 1].Font.Color = Color.Green;

                            if (Convert.ToDouble(gridviewID.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString()) < 0)
                            {

                                objexcelapp.Cells[i + 2, 29].Font.Color = Color.Red;
                                objexcelapp.Cells[i + 2, 29].Font.Size = 13;

                            }


                            objexcelapp.Cells[i + 2, j + 1].Font.Size = 8;

                        }
                        else if (Convert.ToDouble(gridviewID.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString()) < 0)
                        {


                            objexcelapp.Cells[i + 2, j + 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.ColorTranslator.FromHtml("#E7EFF2"));
                            objexcelapp.Cells[i + 2, j + 1].Font.Color = Color.Red;
                            objexcelapp.Cells[i + 2, j + 1].Font.Size = 8;

                        }
                        else
                        {

                            objexcelapp.Cells[i + 2, j + 1].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
                            objexcelapp.Cells[i + 2, j + 1].Font.Color = Color.Black;
                            objexcelapp.Cells[i + 2, j + 1].Font.Size = 8;

                        }



                        objexcelapp.Cells[i + 2, j + 1] = gridviewID.Rows[i].Cells[j].Value.ToString();


                    }

                }

                MessageBox.Show((Convert.ToString("Your excel file exported successfully at ") + folderDlg.SelectedPath + '\\' + excelFilename) + ".xlsx");

                string ExportPathDF = folderDlg.SelectedPath + '\\';
                objexcelapp.ActiveWorkbook.SaveCopyAs((Convert.ToString(ExportPathDF) + excelFilename) + ".xlsx");
                objexcelapp.ActiveWorkbook.Saved = true;
                objexcelapp.Quit();

            }

        }


        //-- 04 . ปุ่ม ค้าหาข้อมูล 
        private void btnSearch_Click(object sender, EventArgs e)
        {

            switch (layoutPanel1.Visible)
            {

                case true:

                    if (cmbWork.Text == "")
                    {

                        MessageBox.Show("กรุณาเลือก Shop ด้วย !!! ");

                    }
                    else
                    {

                        if (Convert.ToInt64(dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[0]) > 2500)
                        {

                            var strYear = Convert.ToInt64(dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[0]) - 543;
                            dateStart = strYear + "-" + dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[1] + "-" + dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[2];
                            //startDate = new DateTime( Convert.ToInt32( strYear ), Convert.ToInt32( dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[1] ), Convert.ToInt32( dtpStart.Value.ToString("yyyy-MM-dd").Split('-')[2] ) );

                        }
                        else
                        {

                            dateStart = dtpStart.Value.ToString("yyyy-MM-dd");
                            //startDate = new DateTime(Convert.ToInt32(dtpStart.Value.ToString("yyyy")), Convert.ToInt32(dtpStart.Value.ToString("MM")), Convert.ToInt32(dtpStart.Value.ToString("dd")));
                        }


                        if (Convert.ToInt64(dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[0]) > 2500)
                        {

                            var strYear = Convert.ToInt64(dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[0]) - 543;
                            dateEnd = strYear + "-" + dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[1] + "-" + dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[2];
                            //stopDate = new DateTime( Convert.ToInt32( strYear ), Convert.ToInt32( dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[1] ), Convert.ToInt32( dtpEnd.Value.ToString("yyyy-MM-dd").Split('-')[2] ) );

                        }
                        else
                        {

                            dateEnd = dtpEnd.Value.ToString("yyyy-MM-dd");
                            //stopDate = new DateTime( Convert.ToInt32(dtpEnd.Value.ToString("yyyy")), Convert.ToInt32(dtpEnd.Value.ToString("MM")), Convert.ToInt32(dtpStart.Value.ToString("dd")));

                        }


                        strWhere = " and v_shop.plordate BETWEEN '" + dateStart + "' AND '" + dateEnd + "'";

                        if (cmbWork.Text != "")
                        {


                            if (cmbWork.Text.Length == 7)
                            {

                                strWhere += " and v_shop.wwrkc like '" + cmbWork.Text + "'";

                            }
                            else
                            {
                                string strWhere_Sub = null;

                                string[] words = cmbWork.Text.Split(',');

                                int row = 0;

                                foreach (var word in words)
                                {
                                    row++;

                                    if (row > 1)
                                    {

                                        strWhere_Sub += $",'{word}'";

                                    }
                                    else
                                    {

                                        strWhere_Sub += $"'{word}'";

                                    }


                                }

                                strWhere += " and v_shop.wwrkc in ( " + strWhere_Sub + ")";

                            }


                        }

                        //-- ดึงข้อมูล RM cost
                        if (ckbRMCost.Checked == true)
                        {

                            selectDataRM();
                            selectDataIn_Out();

                        }

                        try
                        {


                            //-- ดึงข้อมูล RM cost
                            if (ckbRMCost.Checked == true)
                            {

                                selectDataRM();
                                selectDataIn_Out();

                            }



                            lblPoss.Text = "selectData";
                            selectData();

                            CalData();
                            lblPoss.Text = "Success";

                        }
                        catch (Exception)
                        {

                            lblPoss.Text = "Error";

                        }

                        layoutPanel1.Visible = false;

                    }



                    break;
                case false:

                    layoutPanel1.Visible = true;

                    break;

            }

        }


        //-- Process  การทำงาน
        //-- คำนวณข้อมูลในตาราง
        public void CalData()
        {
            //¥

            arrayDate.Clear();
            arrayData.Clear();
            arrayCount.Clear();

            lblPoss.Text = "CalData";

            arrayHeader.Clear();

            //-- ดึงหัวตาราง
            for (var i = 0; i <= dgv1.Columns.Count - 1; i++)
            {

                arrayHeader.Add(dgv1.Columns[i].HeaderText.ToString());

            }


            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {


                var strDate = dgv1.Rows[i].Cells[arrayHeader.IndexOf("Plor Date")].Value;
                var strCode = dgv1.Rows[i].Cells[arrayHeader.IndexOf("Item_Code")].Value;
                var strOrder_ID = dgv1.Rows[i].Cells[arrayHeader.IndexOf("ใบสั่งสินค้า")].Value;

                arrayDate.Add(strDate.ToString());
                arrayData.Add(strCode.ToString());
                arrayCount.Add(strDate.ToString() + "|" + strCode.ToString());


                if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Unit")].Value.ToString() == "?") { dgv1.Rows[i].Cells[arrayHeader.IndexOf("Unit")].Value = "¥"; }

                dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value.ToString())));
                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Cost")].Value.ToString())));
                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value.ToString())));
                dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value.ToString())));

                if (cmbWork.Text == "WC-PD37" || cmbWork.Text == "WC-PD37,WC-PD35" || cmbWork.Text == "WC-PD35,WC-PD37")
                {


                    if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Shop")].Value.ToString() == "WC-PD37")
                    {

                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value = 0;
                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value = 0;

                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(txtPrice.Text);
                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value.ToString()) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString());
                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value.ToString())) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value.ToString()));


                    }
                    else
                    {


                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value = (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value.ToString())).ToString("##0.00");


                    }

                }
                else
                {

                    dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value = (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value.ToString())).ToString("##0.00");

                }


                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value = (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value.ToString()) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight/มัด")].Value.ToString())).ToString("##0.00");

            }


            lblPoss.Text = "Map Date";

            var result = arrayDate.GroupBy(x => x).Select(x => new { key = x.Key, val = x.Count() });

            foreach (var item in result)
            {

                dgv2.Rows.Add(item.key.ToString(), 0);

            }


            lblPoss.Text = " CalDKGSTotal";
            CalDKGSTotal();

            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {

                //Console.WriteLine(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Item_Code")].Value);
                //Console.WriteLine(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value);
                //Console.WriteLine(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS Total")].Value);
                //Console.WriteLine(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value);

                //if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Item_Code")].Value.ToString() == "3-PF-B-CSM-001") { continue; }

                dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value = (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value.ToString()) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS Total")].Value.ToString())) * Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString());
                dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value.ToString()) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value.ToString()))).ToString("##0.00");
                dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value.ToString()) - Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value.ToString()))).ToString("##0.00");
                //dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString()) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value.ToString()))).ToString("##0.00");

            }


            if (ckbRMCost.Checked == true)
            {

                selectDataRM2PD();

            }
            else
            {

                SumDuplicateData();

            }


            lblPoss.Text = " CalDataTotal";
            CalDataTotal();

        }

        //-- กิโลกรัมรวม
        public void CalDKGSTotal()
        {

            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {

                var strDate = dgv1.Rows[i].Cells[arrayHeader.IndexOf("Plor Date")].Value;


                for (var j = 0; j <= dgv2.Rows.Count - 1; j++)
                {

                    var strDate_target = dgv2.Rows[j].Cells[0].Value;

                    if (strDate_target.ToString() == strDate.ToString())
                    {

                        dgv2.Rows[j].Cells[1].Value = Convert.ToDouble(dgv2.Rows[j].Cells[1].Value) + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString());

                    }
                    else
                    {

                        continue;

                    }

                }

            }

            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {

                var strDate = dgv1.Rows[i].Cells[arrayHeader.IndexOf("Plor Date")].Value;

                for (var j = 0; j <= dgv2.Rows.Count - 1; j++)
                {

                    var strDate_target = dgv2.Rows[j].Cells[0].Value;

                    if (strDate_target.ToString() == strDate.ToString())
                    {

                        dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS Total")].Value = Convert.ToDouble(dgv2.Rows[j].Cells[1].Value);

                    }
                    else
                    {

                        continue;

                    }

                }

            }

        }

        //-- หา COST ก่อน ผลิต
        public void selectDataRM2PD()
        {

            //-- หาค่า RM
            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {

                if (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value.ToString()) <= 0) { continue; }

                var strOrder_ID = dgv1.Rows[i].Cells[arrayHeader.IndexOf("ใบสั่งสินค้า")].Value;
                var strCheck = strOrder_ID.ToString().Substring(0, 1);

                var strOrder_ID_target_In = dgv1.Rows[i].Cells[arrayHeader.IndexOf("ใบสั่งสินค้า")].Value;


                Int32 value = 51, j = 0;

                while (j < value)
                {


                    if (j == 0)
                    {

                        //-- หาตัวที่เข้า
                        DataView dv_In = new DataView(ds_in_out.Tables["in_out"]);
                        dv_In.RowFilter = "i_type = 'I' AND plorno = '" + strOrder_ID + "' ";

                        foreach (DataRowView rowView in dv_In)
                        {

                            DataRow row = rowView.Row;
                            if (strCheck.ToString() != row[2].ToString().Substring(0, 1)) { continue; }
                            strOrder_ID_target_In = row[2].ToString().Substring(0, 11);

                        }

                    }
                    else
                    {

                        //-- หาตัวที่เข้า
                        DataView dv_In = new DataView(ds_in_out.Tables["in_out"]);
                        dv_In.RowFilter = "i_type = 'I' AND plorno = '" + strOrder_ID_target_In + "' ";

                        foreach (DataRowView rowView in dv_In)
                        {

                            DataRow row = rowView.Row;
                            if (strCheck.ToString() != row[2].ToString().Substring(0, 1)) { continue; }
                            strOrder_ID_target_In = row[2].ToString().Substring(0, 11);


                        }

                    }

                    j = j + 1;

                }


                //-- หาตัวที่เข้า
                DataView dv_rm = new DataView(ds_rm.Tables["RM"]);
                dv_rm.RowFilter = "plorno = '" + strOrder_ID_target_In + "' ";

                foreach (DataRowView rowView in dv_rm)
                {

                    DataRow row = rowView.Row;
                    dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM/ก่อนผลิต")].Value = Convert.ToDouble(row[4].ToString());

                }

            }

        }

        //-- รวมข้อมูลซ้ำ
        public void SumDuplicateData()
        {


            DataTable dt = dgv1.DataSource as DataTable;
            var resultCount = arrayCount.GroupBy(x => x).Select(x => new { key = x.Key, val = x.Count() });


            //-- Sum ข้อมมูลที่มีเหมือนกัน
            foreach (DataRow row in dt.Rows)
            {

                var strDate = row[0].ToString();
                var strCode = row[2].ToString();
                var keyword = strDate + "|" + strCode;

                int count = 0;
                int count_Item = 0;


                double sale = 0;
                double kg = 0;
                double Bundle = 0;
                double KGS = 0;
                double yield = 0;

                //-- RM Cost
                double rmc = 0;
                double rma = 0;

                //-- Ingredient Cost
                double inc = 0;
                double ina = 0;

                //-- Packaging Cost
                double pac = 0;
                double paa = 0;

                //-- ค่าแรง
                double empc = 0;
                double empa = 0;

                double InPk = 0;
                double Oh = 0;
                double Feright = 0;
                double InPkFy = 0;

                double Loss = 0;
                double Loss1 = 0;



                foreach (var item in resultCount)
                {

                    if (keyword != item.key.ToString()) { continue; }
                    if (Convert.ToInt32(item.val.ToString()) <= 1) { continue; }

                    count_Item = Convert.ToInt32(item.val.ToString());

                    for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
                    {


                        if (strDate.ToString() != dgv1.Rows[i].Cells[arrayHeader.IndexOf("Plor Date")].Value.ToString()) { continue; }
                        if (strCode.ToString() != dgv1.Rows[i].Cells[arrayHeader.IndexOf("Item_Code")].Value.ToString()) { continue; }


                        count++;

                        //-- ถ้าช่อง Check เท่ากับ ค่า X ข้ามไป 
                        if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() == "X" || dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() == "C") { continue; }


                        if (count != count_Item)
                        {

                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value = "X";

                            sale = sale + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value);
                            kg = kg + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("kg/Bd")].Value);
                            Bundle = Bundle + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value);
                            KGS = KGS + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value);
                            yield = yield + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("%Yield")].Value);
                            rmc = rmc + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value);
                            rma = rma + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value);
                            inc = inc + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Cost")].Value);
                            ina = ina + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value);
                            pac = pac + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value);
                            paa = paa + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value);
                            empc = empc + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value);
                            empa = empa + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value);
                            InPk = InPk + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value);
                            Oh = Oh + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value);
                            Feright = Feright + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value);
                            InPkFy = InPkFy + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value);
                            Loss = Loss + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value);
                            Loss1 = Loss1 + Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value);


                            continue;

                        }
                        else
                        {

                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value = "C";

                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value) + sale).ToString("##0.00");
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("kg/Bd")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("kg/Bd")].Value) + kg).ToString("##0.00");
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value) + Bundle;
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value) + KGS;//.ToString("##0.00");
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("%Yield")].Value = (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("%Yield")].Value) + yield) / count_Item;

                            //-- การคำนวณแบบเก่า                        
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value) + rmc;
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Cost")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Cost")].Value) + inc;
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value) + pac;
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value) + empc;

                            if (Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value) != 0)
                            {

                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Cost")].Value = ((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value) + rma) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value)).ToString("##0.00");
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("RM Amount")].Value) + rma;
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Cost")].Value = ((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value) + ina) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value)).ToString("##0.00");
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Ingredient Amount")].Value) + ina;
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Cost")].Value = ((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value) + paa) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value)).ToString("##0.00");
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Packaging Amount")].Value) + paa;
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง/Kg")].Value = ((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value) + empa) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value)).ToString("##0.00");
                                dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("รวมค่าแรง")].Value) + empa;

                            }
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value) + InPk).ToString("##0.00");
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value) + Oh;
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value = Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value) + Feright;
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value) + InPkFy).ToString("##0.00");
                            dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value) + Loss).ToString("##0.00");
                            //dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value = Math.Round(Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value) + Loss1).ToString("##0.00");

                        }

                    }


                }

            }




            int count_Row = 0;

            for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
            {

                if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() != "X")
                {

                    count_Row++;

                }

            }

            lblSum.Text = count_Row.ToString();

        }


        //-- คำนวณค่ารวม
        public void CalDataTotal()
        {

            double saleAll = 0;
            double BundleAll = 0;
            double KGSAll = 0;
            double InPkAll = 0;
            double OhAll = 0;
            double FerightAll = 0;
            double InPkFyAll = 0;
            double LossAll = 0;
            double LossAll1 = 0;

            DataTable dt = dgv1.DataSource as DataTable;
            var result = arrayDate.GroupBy(x => x).Select(x => new { key = x.Key, val = x.Count() });

            foreach (var item in result)
            {

                int row_i = 0;


                double sale = 0;
                double Bundle = 0;
                double KGS = 0;
                double InPk = 0;
                double Oh = 0;
                double Feright = 0;
                double InPkFy = 0;
                double Loss = 0;
                double Loss1 = 0;


                for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
                {

                    if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() == "X") { continue; }
                    if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() != "X") { dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value = "P"; }

                    if (item.key.ToString() == dgv1.Rows[i].Cells[arrayHeader.IndexOf("Plor Date")].Value.ToString())
                    {

                        sale += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value.ToString());
                        Bundle += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value.ToString());
                        KGS += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString());
                        InPk += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value.ToString());
                        Oh += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value.ToString());
                        Feright += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value.ToString());
                        InPkFy += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value.ToString());
                        Loss += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString());
                        //Loss1 += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value.ToString());

                        saleAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("ยอดขาย")].Value.ToString());
                        BundleAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value.ToString());
                        KGSAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("KGS")].Value.ToString());
                        InPkAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L")].Value.ToString());
                        OhAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("OH")].Value.ToString());
                        FerightAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Freight")].Value.ToString());
                        InPkFyAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")].Value.ToString());
                        LossAll += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString());
                        //LossAll1 += Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value.ToString());

                        row_i = Convert.ToInt32(i);

                    }
                    else
                    {

                        continue;

                    }

                }


                DataRow toInsert = dt.NewRow();


                toInsert[arrayHeader.IndexOf("ยอดขาย")] = sale.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("Bundle")] = Bundle.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("KGS")] = KGS.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("In+Pk+D/L")] = InPk.ToString("#,##0.00");


                //--หัวข้อที่มีปัญหา
                toInsert[arrayHeader.IndexOf("OH")] = Oh.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("Freight")] = Feright.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("In+Pk+D/L+FT+RM+OH")] = InPkFy.ToString("#,##0.00");

                toInsert[arrayHeader.IndexOf("กำไร-ขาดทุน")] = Loss.ToString("#,##0.00");

                //-- ต้อง + 1
                toInsert[arrayHeader.IndexOf("กำไร/มัด")] = Loss1.ToString("#,##0.00");
                toInsert[arrayHeader.IndexOf("Check")] = "P";

                dt.Rows.InsertAt(toInsert, row_i + 1);

                dgv1.DataSource = dt;


                for (var i = 0; i <= dgv1.Rows.Count - 1; i++)
                {

                    if (dgv1.Rows[i].Cells[arrayHeader.IndexOf("Check")].Value.ToString() == "X") { continue; }
                    dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร/มัด")].Value = Math.Round((Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString()) / Convert.ToDouble(dgv1.Rows[i].Cells[arrayHeader.IndexOf("Bundle")].Value.ToString()))).ToString("##0.00");

                }


            }


            DataTable dtAll = dgv1.DataSource as DataTable;
            dtAll.Rows.Add(null, null, null, null, null, null, null, null, null, saleAll.ToString("#,##0.00"), null, null, BundleAll.ToString("#,##0.00"), KGSAll.ToString("#,##0.00"), null, null, null, null, null, null, null, null, null, null, InPkAll.ToString("#,##0.00"), OhAll.ToString("#,##0.00"), FerightAll.ToString("#,##0.00"), InPkFyAll.ToString("#,##0.00"), LossAll.ToString("#,##0.00"), (Convert.ToDouble(LossAll) / Convert.ToDouble(BundleAll)).ToString("#,##0.00"), null, null, "P");
            dgv1.DataSource = dtAll;

            DataView dv = new DataView(dtAll);


            //-- เงื่อนไขการโชว์ข้อมูล
            if (txtProduct_Id.Text != "")
            {

                if (ckbRMCost.Checked == true)
                {
                    dgv1.Columns[arrayHeader.IndexOf("Date")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("RM/ก่อนผลิต")].Visible = true;
                    dgv1.Columns[arrayHeader.IndexOf("KGS Total")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("ใบสั่งสินค้า")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Check")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Shop")].Visible = false;
                    dv.RowFilter = "Item_Code = '" + txtProduct_Id.Text + "'";

                }
                else
                {

                    dgv1.Columns[arrayHeader.IndexOf("Date")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("RM/ก่อนผลิต")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("KGS Total")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("ใบสั่งสินค้า")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Check")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Shop")].Visible = false;
                    dv.RowFilter = "Item_Code = '" + txtProduct_Id.Text + "' AND Check = 'P'";

                }


            }
            else
            {

                if (ckbRMCost.Checked == true)
                {

                    dgv1.Columns[arrayHeader.IndexOf("Date")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("RM/ก่อนผลิต")].Visible = true;
                    dgv1.Columns[arrayHeader.IndexOf("KGS Total")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("ใบสั่งสินค้า")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Check")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Shop")].Visible = false;

                }
                else
                {

                    dgv1.Columns[arrayHeader.IndexOf("Date")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("RM/ก่อนผลิต")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("KGS Total")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("ใบสั่งสินค้า")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Check")].Visible = false;
                    dgv1.Columns[arrayHeader.IndexOf("Shop")].Visible = false;
                    dv.RowFilter = "Check = 'P'";

                }

            }


            dgv1.DataSource = dv;


        }


        //-- selectData
        //-- 1 . Data work
        public void selectDataWork()
        {

            if (conn.State == ConnectionState.Open) conn.Close();

            conn.Open();

            string strSql = null;
            strSql = " SELECT * FROM dp_oh_excel ";

            SqlDataAdapter da = new SqlDataAdapter(strSql, conn);
            ds_Work = new DataSet();
            da.Fill(ds_Work, "Work");

            cmbWork.Items.Clear();

            foreach (DataTable table in ds_Work.Tables)
            {

                foreach (DataRow row in table.Rows)
                {

                    object[] values = row.ItemArray;
                    cmbWork.Items.Add(values[0].ToString());

                }

            }


            conn.Close();

        }

        //-- ดึงข้อมูล RM COST ก่อนผลิต
        public void selectDataRM()
        {

            if (conn.State == ConnectionState.Open) conn.Close();

            conn.Open();

            string strSql = null;


            strSql = " SELECT DISTINCT v_shop.drefno ,v_shop_1.* 	";
            strSql += " FROM   vw_shop_in_out v_shop LEFT JOIN ( SELECT plorno,SUM(rm_ucost) AS 'RM Cost',COUNT(plorno) AS 'Row' ,( SUM(rm_ucost) / COUNT(plorno) ) AS 'Total' FROM vw_shop_in_out v_shop WHERE i_type = 'I' GROUP BY plorno ) v_shop_1 ON v_shop.plorno = v_shop_1.plorno ";
            strSql += " WHERE  v_shop.yldbase = 'Y'AND  v_shop.i_type = 'O' AND v_shop.plorno Like 'F2%' ";

            SqlDataAdapter da = new SqlDataAdapter(strSql, conn);
            ds_rm = new DataSet();
            da.Fill(ds_rm, "RM");
            //dgv5.DataSource = ds_rm.Tables["RM"];

            conn.Close();

        }

        //-- ดึงข้อมูล RM COST ก่อนผลิต
        public void selectDataIn_Out()
        {

            if (conn.State == ConnectionState.Open) conn.Close();

            conn.Open();

            string strSql = null;


            strSql = " SELECT i_type,plorno,ilot,drefno ";
            strSql += " FROM vw_shop_in_out ";
            strSql += " WHERE yldbase = 'Y'";

            SqlDataAdapter da = new SqlDataAdapter(strSql, conn);
            ds_in_out = new DataSet();
            da.Fill(ds_in_out, "in_out");
            //dgv5.DataSource = ds_in_out.Tables["in_out"];

            conn.Close();

        }

        //-- ดึงข้อมูลหลัก จาก SQL
        public void selectData()
        {

            if (conn.State == ConnectionState.Open) conn.Close();

            conn.Open();

            string strSql = null;


            strSql = "SELECT DISTINCT v_shop.plordate as 'Plor Date'  , CONVERT(varchar, v_shop.plordate, 101 ) as Date, v_shop.iprod  as Item_Code , v_shop.idesc1 as 'Item Description' , ISNULL(dp_cost_excel.SellingPrice_pcs ,0.00)as 'Selling price/pcs', dp_cost_excel.Unit as 'Unit', dp_cost_excel.Pcs_kg as 'หน่วยขาย', dp_cost_excel.UnitEng2 as 'Unit2',  ISNULL(dp_cost_excel.SellingPrice,0.00) as 'Selling price (THB)' , ISNULL(dp_cost_excel.SellingPrice * t.KGS ,0.00) as ยอดขาย , ISNULL(dp_cost_excel.Freight,0.00) as 'Freight/มัด' ,  CAST(ROUND(ISNULL(v_shop.iioq, 1), 2) as decimal(18, 2))  as 'kg/Bd' , t.KGS as 'Bundle', CAST(ROUND(ISNULL(v_shop.iioq, 1), 2) as decimal(18, 2))  * t.KGS as KGS , CAST( ROUND( ( v_shop.accyld * 100 ),2 ) as decimal(18,2) ) as  '%Yield', 0.00 AS 'RM/ก่อนผลิต',CAST(ROUND( ISNULL(v_shop.rm_ucost, 0.00), 4) as decimal(18, 4)) as 'RM Cost',0.00 as 'RM Amount',";
            strSql += " CAST(ROUND( ISNULL(v_shop.in_ucost, 0.00), 2) as decimal(18, 2)) as 'Ingredient Cost', 0.00 as 'Ingredient Amount' , CAST(ROUND(  ISNULL(v_shop.pk_ucost, 0.00), 2) as decimal(18, 2)) as 'Packaging Cost', 0.00 as 'Packaging Amount' ,CAST(ROUND(ISNULL(v_shop.lb_ucost, 0.00), 4) as decimal(18, 4)) as 'รวมค่าแรง/Kg', 0.00 as 'รวมค่าแรง' , 0.00 as 'In+Pk+D/L' , dp_oh_excel.oh as 'OH' , 0.00 as 'Freight' , 0.00 as 'In+Pk+D/L+FT+RM+OH' , 0.00 as 'กำไร-ขาดทุน' , 0.00 as 'กำไร/มัด' , 0.00 as 'KGS Total' ,v_shop.plorno as 'ใบสั่งสินค้า' ,'P' AS 'Check',v_shop.wwrkc AS 'Shop' ";
            strSql += " FROM vw_shop_in_out v_shop";
            strSql += " LEFT JOIN vw_avg_cost_rm v_rm ON v_shop.iprod = v_rm.iprod AND v_shop.ilot = v_rm.ilot AND v_shop.drefno = v_rm.drefno AND v_shop.i_type = 'I' ";
            strSql += " LEFT JOIN(SELECT plor.plordate, assinp.iprod, assinp.ilot, assinp.drefno, sum(assinp.iqty) iqty";
            strSql += " FROM plor INNER JOIN assinp ON plor.plorno = assinp.plorno AND plor.plorstat = 'E' GROUP BY  plor.plordate, assinp.iprod, assinp.ilot, assinp.drefno ) ";
            strSql += " assinp ON v_shop.plordate = assinp.plordate AND v_shop.iprod = assinp.iprod AND v_shop.ilot = assinp.ilot AND v_shop.drefno = assinp.drefno";
            strSql += " AND v_shop.i_type = 'O' AND  v_shop.ittype = 'S'  LEFT JOIN iim ON v_shop.iprod = iim.iprod ";
            strSql += " LEFT JOIN vw_fg_foh_cost fohexp ON convert(varchar(7), v_shop.plordate, 126) = fohexp.plor_mth AND v_shop.wwrkc = fohexp.wwrkc";
            strSql += " LEFT JOIN lwk ON v_shop.wwrkc = lwk.wwrkc";
            strSql += " LEFT JOIN dp_cost_excel ON v_shop.iprod = dp_cost_excel.iprod ";
            strSql += " LEFT JOIN dp_oh_excel ON v_shop.wwrkc = dp_oh_excel.wwrkc ";
            strSql += " LEFT JOIN (SELECT DISTINCT v_shop.iprod	,   CAST(ROUND( ( sum(v_shop.iqty) ), 2) as decimal(18, 2)) as  'KGS'  , v_shop.plorno  FROM   vw_shop_in_out v_shop WHERE  v_shop.i_type = 'O' AND (v_shop.ittype = 'F' OR v_shop.iprod LIKE 'SE-P%' ) GROUP BY  v_shop.iprod ,v_shop.plorno ) t ON v_shop.iprod = t.iprod AND v_shop.plorno = t.plorno  ";
            strSql += " WHERE v_shop.i_type = 'O' AND (v_shop.ittype = 'F') " + strWhere;

            SqlDataAdapter da = new SqlDataAdapter(strSql, conn);
            DataSet ds = new DataSet();
            da.Fill(ds, "Cost");
            dgv1.DataSource = ds.Tables["Cost"];

            conn.Close();

            lblSum.Text = ds.Tables["Cost"].Rows.Count.ToString();

        }

        //-- ให้ช่อง  txtPrice กรอกได้แต่ตัวเลข
        private void txtPrice_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (!(char.IsDigit(e.KeyChar) || char.IsControl(e.KeyChar) || (char)('.') == (e.KeyChar)))
            {

                e.Handled = true;

            }

        }

        //-- ให้ช่อง  cmbWork กรอกข้อมูลไม่ได้
        private void cmbWork_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void cmbWork_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (cmbWork.Text == "WC-PD37" || cmbWork.Text == "WC-PD37,WC-PD35" || cmbWork.Text == "WC-PD35,WC-PD37")
            {

                lblPrice.Visible = true;
                txtPrice.Visible = true;
                txtPrice.Enabled = true;
                txtPrice.Text = "0";

            }
            else
            {

                lblPrice.Visible = false;
                txtPrice.Visible = false;
                txtPrice.Enabled = false;
                txtPrice.Text = "0";

            }

        }

        private void dgv1_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {

            arrayHeader.Clear();

            //-- ดึงหัวตาราง
            for (var i = 0; i <= dgv1.Columns.Count - 1; i++)
            {

                arrayHeader.Add(dgv1.Columns[i].HeaderText.ToString());


            }


            int iRow = e.RowIndex;
            DataGridViewRow r = dgv1.Rows[iRow];

            if (r.Cells[arrayHeader.IndexOf("Plor Date")].Value.ToString() != "")
            {

                if (Convert.ToDouble(r.Cells[arrayHeader.IndexOf("กำไร-ขาดทุน")].Value.ToString()) < 0)
                {

                    r.DefaultCellStyle.BackColor = System.Drawing.ColorTranslator.FromHtml("#E7EFF2");
                    r.DefaultCellStyle.ForeColor = System.Drawing.Color.Red;

                }
                else
                {

                    r.DefaultCellStyle.BackColor = System.Drawing.Color.White;
                    r.DefaultCellStyle.ForeColor = System.Drawing.Color.Black;

                }


            }
            else
            {

                r.DefaultCellStyle.BackColor = System.Drawing.Color.LightYellow;
                r.DefaultCellStyle.ForeColor = System.Drawing.Color.Green;

            }


        }

    }

}
