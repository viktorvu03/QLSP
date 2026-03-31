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

namespace on_tap_ck
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        // khai bao thong so
        string strCon = @"Data Source=M11;Initial Catalog=quan_ly_san_pham;Integrated Security=True";

        SqlConnection sqlCon = null;

        DataTable dt = null;
        SqlDataAdapter da = null;

        // ham ket noi csdl
        private SqlConnection MoKetNoi()
        {
            try
            {
                if (sqlCon == null)
                    sqlCon = new SqlConnection(strCon);
                if (sqlCon.State == ConnectionState.Closed)
                    sqlCon.Open();
                return sqlCon;
            }
            catch(Exception ex)
            {
                MessageBox.Show(
                    "Lỗi không kết nối CSDL: " + ex.Message,
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return null;
            }
        }

        // ham hien thi danh sach san pham
        public void HienThiDsSanPham()
        {
            sqlCon = MoKetNoi();
            if(sqlCon==null)
            {
                MessageBox.Show("Không có kết nối với CSDL");
                return;
            }
            else
            {
                try
                {
                    // doi tuong thuc thi truy van
                    SqlCommand sqlCmd = new SqlCommand();
                    sqlCmd.CommandType = CommandType.Text;
                    sqlCmd.CommandText = "select * from tblSanPham";

                    // gan vao ket noi
                    sqlCmd.Connection = sqlCon;

                    // lay va nhan du lieu
                    dt = new DataTable();
                    da = new SqlDataAdapter();
                    da.SelectCommand = sqlCmd;
                    da.Fill(dt);

                    dgvDanhSach.DataSource = dt;

                    // khg auto select tren datagridview
                    dgvDanhSach.Rows[0].Selected = false;

                    SqlCommandBuilder builder= new SqlCommandBuilder(da);
                }
                catch(Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ham tim kiem theo ma sp
        private void TimKiemTheoMaSP(string masp)
        {
            sqlCon = MoKetNoi();
            if (sqlCon == null)
            {
                MessageBox.Show("Không có kết nối với CSDL");
                return;
            }
            else
            {
                try
                {
                    // doi tuong thuc thi truy van
                    SqlCommand sqlCmd = new SqlCommand();
                    sqlCmd.CommandType = CommandType.Text;
                    sqlCmd.CommandText = "select * from tblSanPham where MaSP = '" + masp + "'";

                    // gan vao ket noi
                    sqlCmd.Connection = sqlCon;

                    // lay va nhan du lieu
                    dt = new DataTable();
                    da = new SqlDataAdapter();
                    da.SelectCommand = sqlCmd;
                    da.Fill(dt);

                    dgvDanhSach.DataSource = dt;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ham tim kiem theo ten sp
        private void TimKiemTheoTenSP(string tensp)
        {
            sqlCon = MoKetNoi();
            if (sqlCon == null)
            {
                MessageBox.Show("Không có kết nối với CSDL");
                return;
            }
            else
            {
                try
                {
                    // doi tuong thuc thi truy van
                    SqlCommand sqlCmd = new SqlCommand();
                    sqlCmd.CommandType = CommandType.Text;
                    sqlCmd.CommandText = "select * from tblSanPham where TenSP like '%" + tensp + "%'";

                    // gan vao ket noi
                    sqlCmd.Connection = sqlCon;

                    // lay va nhan du lieu
                    dt = new DataTable();
                    da = new SqlDataAdapter();
                    da.SelectCommand = sqlCmd;
                    da.Fill(dt);

                    dgvDanhSach.DataSource = dt;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ham xoa bo du lieu da nhap
        private void XoaDuLieuForm()
        {
            txtMaSP.Clear();
            txtTenSP.Clear();
            txtMoTa.Clear();
        }

        // ham them moi du lieu vao vsdl
        private bool ThemMoiSanPham(List<string> sp)
        {
            // sinh ra 1 hang moi
            DataRow newRow = dt.NewRow();

            // fill du lieu vao hang moi vua tao
            newRow["MaSP"] = sp[0];
            newRow["TenSP"] = sp[1];
            newRow["LoaiSP"] = sp[2];
            newRow["KichThuoc"] = sp[3];
            newRow["NgaySX"] = sp[4];
            newRow["MoTa"] = sp[5];

            // them dong moi vao datatable
            dt.Rows.Add(newRow);

            // gan lai du lieu len dgv
            dgvDanhSach.DataSource = dt;

            int kq=da.Update(dt);
            if (kq > 0)
                return true;
            else
                return false;
        }

        // ham chinh sua du lieu
        private bool ChinhSuaDuLieu(List<string> sanPham)
        {
            dt.Rows[vt]["MaSP"] = sanPham[0];
            dt.Rows[vt]["TenSP"] = sanPham[1];
            dt.Rows[vt]["LoaiSP"] = sanPham[2];
            dt.Rows[vt]["KichThuoc"] = sanPham[3];
            dt.Rows[vt]["NgaySX"] = sanPham[4];
            dt.Rows[vt]["MoTa"] = sanPham[5];

            int kq = da.Update(dt);
            if (kq > 0)
                return true;
            else
                return false;
        }

        // ham xoa san pham
        private bool XoaSanPham()
        {
            DataRow row = dt.Rows[vt];
            row.Delete();
            dgvDanhSach.DataSource = dt;
            int kq = da.Update(dt);
            if (kq > 0)
                return true;
            else
                return false;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            HienThiDsSanPham();

            // hien thi loai sp
            cbLoaiSP.Items.Clear();
            cbLoaiSP.Items.Add("Văn phòng phẩm");
            cbLoaiSP.Items.Add("Đồ dùng học sinh");
            cbLoaiSP.Items.Add("Thực phẩm");
            cbLoaiSP.SelectedIndex = 0;

            // hien thi kichthuoc
            cbKichThuoc.Items.Clear();
            cbKichThuoc.Items.Add("Bé");
            cbKichThuoc.Items.Add("Vừa");
            cbKichThuoc.Items.Add("Lớn");
            cbKichThuoc.SelectedIndex = 0;

            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            gbTTCT.Enabled = false;
        }

        private void btnTimKiem_Click(object sender, EventArgs e)
        {
            if(radMaSP.Checked)
            {
                // tim kiem theo ma sp
                string masp = txtTkMaSP.Text.Trim();
                if(masp.Equals(""))
                {
                    MessageBox.Show("Bạn chưa nhập dữ liệu tìm kiếm cho Mã SP!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtTkMaSP.Focus();
                }
                else
                {
                    TimKiemTheoMaSP(masp);
                }
            }
            else if (radTenSP.Checked)
            {
                // tim kiem theo ten sp
                string tensp = txtTkTenSP.Text.Trim();
                if (tensp.Equals(""))
                {
                    MessageBox.Show("Bạn chưa nhập dữ liệu tìm kiếm cho Tên SP!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtTkTenSP.Focus();
                }
                else
                {
                    TimKiemTheoTenSP(tensp);
                }
            }
            else
            {
                MessageBox.Show("Bạn chưa chọn Tiêu chí tìm kiếm!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
        }

        private void btnReload_Click(object sender, EventArgs e)
        {
            HienThiDsSanPham();
        }

        // bien de kiem tra khi nao nguoi dung thuc hien chuc nang gi
        int kt = 0;

        private void btnThem_Click(object sender, EventArgs e)
        {
            gbTTCT.Enabled = true;
            kt = 1;
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            gbTTCT.Enabled = true;
            kt = 2;
        }

        private void btnLuu_Click(object sender, EventArgs e)
        {
            // lay du lieu tren giao dien
            string maSP = txtMaSP.Text.Trim();
            string tenSP = txtTenSP.Text.Trim();
            string loaiSP = cbLoaiSP.SelectedItem.ToString();
            string kichThuoc = cbKichThuoc.SelectedItem.ToString();
            string ngaySX = dtpNgaySX.Value.Month + "/" + dtpNgaySX.Value.Day + "/" + dtpNgaySX.Value.Year;
            string moTa = txtMoTa.Text.Trim();

            // gop cac truong thong tin vao 1 bien
            List<string> sanPham = new List<string>();
            sanPham.Add(maSP);
            sanPham.Add(tenSP);
            sanPham.Add(loaiSP);
            sanPham.Add(kichThuoc);
            sanPham.Add(ngaySX);
            sanPham.Add(moTa);

            if(kt==1)
            {
                // thuc hien chuc nang them
                bool kq = ThemMoiSanPham(sanPham);
                if(kq)
                {
                    MessageBox.Show("Thêm mới sản phẩm thành công","Thông báo",MessageBoxButtons.OK,MessageBoxIcon.Information); ;
                    HienThiDsSanPham();
                    XoaDuLieuForm();
                    gbTTCT.Enabled = false;
                }
                else
                {
                    MessageBox.Show(
                        "Thêm mới sản phẩm không thành công",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                        );
                    XoaDuLieuForm();
                    gbTTCT.Enabled = false;
                }
            }
            else if(kt==2)
            {
                // thuc hien chuc nang chinh sua
                bool kq = ChinhSuaDuLieu(sanPham);
                if (kq)
                {
                    MessageBox.Show("Chỉnh sửa sản phẩm thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information); ;
                    HienThiDsSanPham();
                    XoaDuLieuForm();
                    gbTTCT.Enabled = false;
                    btnSua.Enabled = false;
                }
                else
                {
                    MessageBox.Show(
                        "Chỉnh sửa sản phẩm không thành công",
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                        );
                    XoaDuLieuForm();
                    gbTTCT.Enabled = false;
                    btnSua.Enabled = false;
                }
            }
        }

        // xac dinh vi tri dong da chon tren dgv
        int vt = -1;

        private void dgvDanhSach_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            btnSua.Enabled = true;
            btnXoa.Enabled = true;

            // fill du lieu tu dgv sang gbttct
            vt = e.RowIndex;

            // xac dinh hang da chon
            DataGridViewRow row = dgvDanhSach.Rows[vt];

            // do du lieu
            txtMaSP.Text = row.Cells["MaSP"].Value.ToString().Trim();
            txtTenSP.Text = row.Cells["TenSP"].Value.ToString().Trim();
            string loaiSP = row.Cells["LoaiSP"].Value.ToString().Trim();
            if (loaiSP.Equals("Văn phòng phẩm"))
                cbLoaiSP.SelectedIndex = 0;
            else if (loaiSP.Equals("Đồ dùng học sinh"))
                cbLoaiSP.SelectedIndex = 1;
            else if (loaiSP.Equals("Thực phẩm"))
                cbLoaiSP.SelectedIndex = 2;
            string kichThuoc = row.Cells["KichThuoc"].Value.ToString().Trim();
            if (kichThuoc.Equals("Bé"))
                cbKichThuoc.SelectedIndex = 0;
            else if (kichThuoc.Equals("Vừa"))
                cbKichThuoc.SelectedIndex = 1;
            else if (kichThuoc.Equals("Lớn"))
                cbKichThuoc.SelectedIndex = 2;
            string nsx = row.Cells["NgaySX"].Value.ToString().Trim().Split(' ')[0];
            string thang = nsx.Split('/')[0];
            string ngay = nsx.Split('/')[1];
            string nam = nsx.Split('/')[2];
            dtpNgaySX.Value = new DateTime(int.Parse(nam), int.Parse(thang), int.Parse(ngay));
            txtMoTa.Text = row.Cells["MoTa"].Value.ToString();
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
                "Bạn có thực sự muốn xóa hay không?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);
            if(result==DialogResult.Yes)
            {
                bool kq = XoaSanPham();
                if(kq)
                {
                    MessageBox.Show("Xóa thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    XoaDuLieuForm();
                    HienThiDsSanPham();
                    btnXoa.Enabled = false;
                    btnSua.Enabled = false;
                }
                else
                {
                    MessageBox.Show("Xóa không thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    XoaDuLieuForm();
                    btnXoa.Enabled = false;
                    btnSua.Enabled = false;
                }
            }
        }
    }
}
