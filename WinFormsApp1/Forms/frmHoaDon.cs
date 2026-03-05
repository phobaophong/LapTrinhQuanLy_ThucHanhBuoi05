using ClosedXML.Excel;
using Microsoft.EntityFrameworkCore;
using QuanLyBanHang.Data;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace QuanLyBanHang.Forms
{
    public partial class frmHoaDon : Form
    {
        public frmHoaDon()
        {
            InitializeComponent();
        }
        QLBHDbContext context = new QLBHDbContext();    // Khởi tạo biến ngữ cảnh CSDL 
        int id;                                         // Lấy mã hóa đơn (dùng cho Sửa và Xóa) 
        private void frmHoaDon_Load(object sender, EventArgs e)
        {
            LoadHoaDon();
        }
        private void LoadHoaDon()
        {
            dataGridView.AutoGenerateColumns = false;

            List<DanhSachHoaDon> hd = context.HoaDon.Select(r => new DanhSachHoaDon
            {
                ID = r.ID,
                NhanVienID = r.NhanVienID,
                HoVaTenNhanVien = r.NhanVien.HoVaTen,
                KhachHangID = r.KhachHangID,
                HoVaTenKhachHang = r.KhachHang.HoVaTen,
                NgayLap = r.NgayLap,
                GhiChuHoaDon = r.GhiChuHoaDon,
                TongTienHoaDon = (double?)r.HoaDon_ChiTiet.Sum(ct => (decimal?)ct.SoLuongBan * ct.DonGiaBan) ?? 0,
                XemChiTiet = "Xem chi tiết"
            }).ToList();

            dataGridView.DataSource = hd;
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            id = Convert.ToInt32(dataGridView.CurrentRow.Cells["ID"].Value.ToString());
            using (frmHoaDon_ChiTiet chiTiet = new frmHoaDon_ChiTiet(id))
            {
                chiTiet.ShowDialog();
            }
            LoadHoaDon();
        }

        private void btnLapHoaDon_Click(object sender, EventArgs e)
        {
            using (frmHoaDon_ChiTiet chiTiet = new frmHoaDon_ChiTiet())
            {
                chiTiet.ShowDialog();
            }
            LoadHoaDon();
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (dataGridView.CurrentRow == null)
            {
                MessageBox.Show("Vui lòng chọn hóa đơn cần xóa.");
                return;
            }

            id = Convert.ToInt32(dataGridView.CurrentRow.Cells["ID"].Value);

            DialogResult result = MessageBox.Show(
                "Bạn có chắc muốn xóa hóa đơn này?",
                "Xác nhận xóa",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (result == DialogResult.Yes)
            {
                var hoaDon = context.HoaDon
                    .Include(r => r.HoaDon_ChiTiet)
                    .FirstOrDefault(r => r.ID == id);

                if (hoaDon != null)
                {

                    context.HoaDon_ChiTiet.RemoveRange(hoaDon.HoaDon_ChiTiet);

                    context.HoaDon.Remove(hoaDon);

                    context.SaveChanges();

                    MessageBox.Show("Xóa thành công!");

                    LoadHoaDon();
                }
            }
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnTimKiem_Click(object sender, EventArgs e)
        {
            string tuKhoa = txtTimKiemKhachHang.Text.Trim();

            dataGridView.AutoGenerateColumns = false;

            var hd = context.HoaDon
                .Where(r =>
                    string.IsNullOrEmpty(tuKhoa) ||
                    r.KhachHang.HoVaTen.Contains(tuKhoa) ||
                    r.NhanVien.HoVaTen.Contains(tuKhoa) ||
                    r.ID.ToString().Contains(tuKhoa))
                .Select(r => new DanhSachHoaDon
                {
                    ID = r.ID,
                    NhanVienID = r.NhanVienID,
                    HoVaTenNhanVien = r.NhanVien.HoVaTen,
                    KhachHangID = r.KhachHangID,
                    HoVaTenKhachHang = r.KhachHang.HoVaTen,
                    NgayLap = r.NgayLap,
                    GhiChuHoaDon = r.GhiChuHoaDon,
                    TongTienHoaDon = (double?)r.HoaDon_ChiTiet
                                        .Sum(ct => (decimal?)ct.SoLuongBan * ct.DonGiaBan) ?? 0,
                    XemChiTiet = "Xem chi tiết"
                })
                .ToList();

            dataGridView.DataSource = hd;

        }

        private void dataGridView_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            // kiểm tra đúng cột XemChiTiet
            if (dataGridView.Columns[e.ColumnIndex].Name == "XemChiTiet")
            {
                int idHoaDon = Convert.ToInt32(
                    dataGridView.Rows[e.RowIndex].Cells["ID"].Value);

                using (frmHoaDon_ChiTiet f = new frmHoaDon_ChiTiet(idHoaDon))
                {
                    f.ShowDialog();
                }

                LoadHoaDon();
            }
        }

        private void btnInHoaDon_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Chưa kết nối máy in!!!");
        }

        private void btnNhap_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Title = "Nhập dữ liệu từ tập tin Excel";
            openFileDialog.Filter = "Tập tin Excel|*.xls;*.xlsx";
            openFileDialog.Multiselect = false;

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    using (XLWorkbook workbook = new XLWorkbook(openFileDialog.FileName))
                    {
                        // HoaDon
                        IXLWorksheet worksheetHoaDon = workbook.Worksheet("HoaDon");
                        DataTable tableHoaDon = new DataTable();
                        bool firstRow = true;
                        string readRange = "1:1";

                        foreach (IXLRow row in worksheetHoaDon.RowsUsed())
                        {
                            if (firstRow)
                            {
                                readRange = string.Format("{0}:{1}", 1, row.LastCellUsed().Address.ColumnNumber);
                                foreach (IXLCell cell in row.Cells(readRange))
                                    tableHoaDon.Columns.Add(cell.Value.ToString());
                                firstRow = false;
                            }
                            else
                            {
                                tableHoaDon.Rows.Add();
                                int cellIndex = 0;
                                foreach (IXLCell cell in row.Cells(readRange))
                                {
                                    tableHoaDon.Rows[tableHoaDon.Rows.Count - 1][cellIndex] = cell.Value.ToString();
                                    cellIndex++;
                                }
                            }
                        }

                        foreach (DataRow r in tableHoaDon.Rows)
                        {
                            HoaDon hd = new HoaDon();
                            hd.NhanVienID = Convert.ToInt32(r["NhanVienID"]);
                            hd.KhachHangID = Convert.ToInt32(r["KhachHangID"]);
                            hd.NgayLap = Convert.ToDateTime(r["NgayLap"]);
                            hd.GhiChuHoaDon = r["GhiChuHoaDon"].ToString();

                            context.HoaDon.Add(hd);
                        }

                        context.SaveChanges();

                        // HoaDon_ChiTiet
                        IXLWorksheet worksheetChiTiet = workbook.Worksheet("HoaDon_ChiTiet");
                        DataTable tableChiTiet = new DataTable();
                        firstRow = true;

                        foreach (IXLRow row in worksheetChiTiet.RowsUsed())
                        {
                            if (firstRow)
                            {
                                readRange = string.Format("{0}:{1}", 1, row.LastCellUsed().Address.ColumnNumber);
                                foreach (IXLCell cell in row.Cells(readRange))
                                    tableChiTiet.Columns.Add(cell.Value.ToString());
                                firstRow = false;
                            }
                            else
                            {
                                tableChiTiet.Rows.Add();
                                int cellIndex = 0;
                                foreach (IXLCell cell in row.Cells(readRange))
                                {
                                    tableChiTiet.Rows[tableChiTiet.Rows.Count - 1][cellIndex] = cell.Value.ToString();
                                    cellIndex++;
                                }
                            }
                        }

                        foreach (DataRow r in tableChiTiet.Rows)
                        {
                            HoaDon_ChiTiet ct = new HoaDon_ChiTiet();
                            ct.HoaDonID = Convert.ToInt32(r["HoaDonID"]);
                            ct.SanPhamID = Convert.ToInt32(r["SanPhamID"]);
                            ct.SoLuongBan = Convert.ToInt16(r["SoLuongBan"]);
                            ct.DonGiaBan = Convert.ToInt32(r["DonGiaBan"]);

                            context.HoaDon_ChiTiet.Add(ct);
                        }

                        context.SaveChanges();

                        MessageBox.Show("Đã nhập thành công dữ liệu Hóa Đơn và Chi Tiết.",
                            "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        frmHoaDon_Load(sender, e);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Lỗi",
                        MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }
            }
        }

        private void btnXuat_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.Title = "Xuất dữ liệu ra tập tin Excel";
            saveFileDialog.Filter = "Tập tin Excel|*.xls;*.xlsx";
            saveFileDialog.FileName = "HoaDon_" +
                DateTime.Now.ToShortDateString().Replace("/", "_") + ".xlsx";

            if (saveFileDialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    // HoaDon
                    DataTable tableHoaDon = new DataTable();
                    tableHoaDon.Columns.AddRange(new DataColumn[]
                    {
                new DataColumn("ID", typeof(int)),
                new DataColumn("NhanVienID", typeof(int)),
                new DataColumn("KhachHangID", typeof(int)),
                new DataColumn("NgayLap", typeof(DateTime)),
                new DataColumn("GhiChuHoaDon", typeof(string))
                    });

                    var hoaDon = context.HoaDon.ToList();
                    foreach (var h in hoaDon)
                    {
                        tableHoaDon.Rows.Add(h.ID, h.NhanVienID,
                            h.KhachHangID, h.NgayLap, h.GhiChuHoaDon);
                    }

                    // HoaDon_ChiTiet
                    DataTable tableChiTiet = new DataTable();
                    tableChiTiet.Columns.AddRange(new DataColumn[]
                    {
                        new DataColumn("ID", typeof(int)),
                        new DataColumn("HoaDonID", typeof(int)),
                        new DataColumn("SanPhamID", typeof(int)),
                        new DataColumn("SoLuongBan", typeof(short)),
                        new DataColumn("DonGiaBan", typeof(int))
                    });

                    var chiTiet = context.HoaDon_ChiTiet.ToList();
                    foreach (var c in chiTiet)
                    {
                        tableChiTiet.Rows.Add(c.ID, c.HoaDonID,
                            c.SanPhamID, c.SoLuongBan, c.DonGiaBan);
                    }

                    using (XLWorkbook wb = new XLWorkbook())
                    {
                        wb.Worksheets.Add(tableHoaDon, "HoaDon");
                        wb.Worksheets.Add(tableChiTiet, "HoaDon_ChiTiet");

                        wb.SaveAs(saveFileDialog.FileName);

                        MessageBox.Show("Đã xuất dữ liệu ra tập tin Excel thành công.",
                            "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Lỗi",
                        MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }
            }
        }
    }
}
