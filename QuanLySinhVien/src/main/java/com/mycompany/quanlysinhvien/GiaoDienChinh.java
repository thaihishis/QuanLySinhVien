
package com.mycompany.quanlysinhvien;

import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import java.awt.*;
import java.sql.*;
import javax.swing.JFileChooser;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.DataFormatter;

public class GiaoDienChinh extends JFrame {

    private JTextField txtMaSV, txtHoTen, txtNgaySinh;
    private JTextField txtGioiTinh, txtDiaChi, txtSDT;
    private JTextField txtMaLop, txtEmail, txtLop;

    private JTable table;
    private DefaultTableModel model;

    public GiaoDienChinh() {

        setTitle("PHAN MEM QUAN LY SINH VIEN");
        setSize(1100, 650);
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setLocationRelativeTo(null);

        // Tieu de
JLabel lblTitle = new JLabel(
        "QUAN LY SINH VIEN",
        JLabel.CENTER
);

lblTitle.setFont(new Font("Arial", Font.BOLD, 28));
lblTitle.setForeground(new Color(30, 60, 100));
lblTitle.setBorder(
        BorderFactory.createEmptyBorder(20, 0, 20, 0)
);

        add(lblTitle, BorderLayout.NORTH);

        // Form nhap thong tin
        JPanel pnlForm = new JPanel(new GridLayout(3, 6, 10, 10));
        // Lam dep form nhap thong tin
pnlForm.setBackground(new Color(245, 248, 252));

pnlForm.setBorder(BorderFactory.createTitledBorder(
        BorderFactory.createLineBorder(new Color(45, 85, 140), 2),
        "THONG TIN SINH VIEN",
        0,
        0,
        new Font("Arial", Font.BOLD, 14),
        new Color(30, 60, 100)       
));

        txtMaSV = new JTextField();
        txtHoTen = new JTextField();
        txtNgaySinh = new JTextField();
        txtGioiTinh = new JTextField();
        txtDiaChi = new JTextField();
        txtSDT = new JTextField();
        txtMaLop = new JTextField();
        txtEmail = new JTextField();
        txtLop = new JTextField();
        // Cai dat font cho cac o nhap
JTextField[] fields = {
    txtMaSV, txtHoTen, txtNgaySinh,
    txtGioiTinh, txtDiaChi, txtSDT,
    txtMaLop, txtEmail, txtLop
};

for (JTextField field : fields) {
    field.setFont(new Font("Arial", Font.PLAIN, 14));
}

        pnlForm.add(new JLabel("Ma sinh vien:"));
        pnlForm.add(txtMaSV);

        pnlForm.add(new JLabel("Ho ten:"));
        pnlForm.add(txtHoTen);

        pnlForm.add(new JLabel("Ngay sinh:"));
        pnlForm.add(txtNgaySinh);

        pnlForm.add(new JLabel("Gioi tinh:"));
        pnlForm.add(txtGioiTinh);

        pnlForm.add(new JLabel("Dia chi:"));
        pnlForm.add(txtDiaChi);

        pnlForm.add(new JLabel("So dien thoai:"));
        pnlForm.add(txtSDT);

        pnlForm.add(new JLabel("Ma lop:"));
        pnlForm.add(txtMaLop);

        pnlForm.add(new JLabel("Email:"));
        pnlForm.add(txtEmail);

        pnlForm.add(new JLabel("Ten lop:"));
        pnlForm.add(txtLop);
        // Cai dat font cho nhan thong tin
for (Component component : pnlForm.getComponents()) {
    if (component instanceof JLabel label) {
        label.setFont(new Font("Arial", Font.BOLD, 13));
        label.setForeground(new Color(50, 60, 75));
    }
}

        // Bang danh sach sinh vien
        String[] columns = {
            "Ma SV",
            "Ho ten",
            "Ngay sinh",
            "Gioi tinh",
            "Dia chi",
            "So dien thoai",
            "Ma lop",
            "Email",
            "Ten lop"
        };

        model = new DefaultTableModel(columns, 0);
        table = new JTable(model);

        table.setRowHeight(25);
        // Lam dep bang danh sach sinh vien
table.setFont(new java.awt.Font("Arial", java.awt.Font.PLAIN, 14));
table.setRowHeight(30);

table.setSelectionBackground(new java.awt.Color(184, 207, 229));
table.setSelectionForeground(java.awt.Color.BLACK);

table.setGridColor(new java.awt.Color(220, 220, 220));

table.getTableHeader().setFont(
        new java.awt.Font("Arial", java.awt.Font.BOLD, 14)
);

table.getTableHeader().setBackground(
        new java.awt.Color(45, 85, 140)
);

table.getTableHeader().setForeground(java.awt.Color.WHITE);
        table.getSelectionModel().addListSelectionListener(e -> {

    if (!e.getValueIsAdjusting()) {

        int row = table.getSelectedRow();

        if (row >= 0) {

            txtMaSV.setText(model.getValueAt(row, 0).toString());
            txtHoTen.setText(model.getValueAt(row, 1).toString());
            txtNgaySinh.setText(model.getValueAt(row, 2).toString());
            txtGioiTinh.setText(model.getValueAt(row, 3).toString());
            txtDiaChi.setText(model.getValueAt(row, 4).toString());
            txtSDT.setText(model.getValueAt(row, 5).toString());
            txtMaLop.setText(model.getValueAt(row, 6).toString());
            txtEmail.setText(model.getValueAt(row, 7).toString());
            txtLop.setText(model.getValueAt(row, 8).toString());
        }
    }
});

        JScrollPane scrollPane = new JScrollPane(table);

        // Cac nut chuc nang
        JPanel pnlButton = new JPanel();

        JButton btnThem = new JButton("Them");
        JButton btnSua = new JButton("Sua");
        JButton btnXoa = new JButton("Xoa");
        JButton btnTimKiem = new JButton("Tim kiem");
        JButton btnLamMoi = new JButton("Lam moi");
        JButton btnXuatExcel = new JButton("Xuat Excel");
        JButton btnNhapExcel = new JButton("Nhap Excel");
        // Cai dat giao dien cac nut
JButton[] buttons = {
    btnThem, btnSua, btnXoa, btnTimKiem,
    btnLamMoi, btnXuatExcel, btnNhapExcel
};

for (JButton button : buttons) {
    button.setFont(new java.awt.Font("Arial", java.awt.Font.BOLD, 13));
    button.setForeground(java.awt.Color.WHITE);
    button.setFocusPainted(false);
    button.setBorderPainted(false);
    button.setOpaque(true);
    button.setPreferredSize(new java.awt.Dimension(110, 35));
}

btnThem.setBackground(new java.awt.Color(40, 167, 69));
btnSua.setBackground(new java.awt.Color(0, 123, 255));
btnXoa.setBackground(new java.awt.Color(220, 53, 69));
btnTimKiem.setBackground(new java.awt.Color(255, 193, 7));
btnTimKiem.setForeground(java.awt.Color.BLACK);
btnLamMoi.setBackground(new java.awt.Color(108, 117, 125));
btnXuatExcel.setBackground(new java.awt.Color(0, 150, 136));
btnNhapExcel.setBackground(new java.awt.Color(63, 81, 181));
        btnThem.addActionListener(e -> themSinhVien());
        btnSua.addActionListener(e -> suaSinhVien());
        btnXoa.addActionListener(e -> xoaSinhVien());
        btnTimKiem.addActionListener(e -> timKiemSinhVien());
        btnLamMoi.addActionListener(e -> lamMoi());
        btnXuatExcel.addActionListener(e -> xuatExcel());
        btnNhapExcel.addActionListener(e -> nhapExcel());

        pnlButton.add(btnThem);
        pnlButton.add(btnSua);
        pnlButton.add(btnXoa);
        pnlButton.add(btnTimKiem);
        pnlButton.add(btnLamMoi);
        pnlButton.add(btnXuatExcel);
        pnlButton.add(btnNhapExcel);

        // Khu vuc trung tam
        JPanel pnlCenter = new JPanel(new BorderLayout(10, 10));

        pnlCenter.setBorder(
                BorderFactory.createEmptyBorder(10, 10, 10, 10)
        );

        pnlCenter.add(pnlForm, BorderLayout.NORTH);
        pnlCenter.add(scrollPane, BorderLayout.CENTER);
        pnlCenter.add(pnlButton, BorderLayout.SOUTH);

        add(pnlCenter, BorderLayout.CENTER);

        // Tu dong tai du lieu tu SQL Server
        loadSinhVien();
    }

    // Ham tai danh sach sinh vien
    private void loadSinhVien() {

        model.setRowCount(0);

        String sql = "SELECT MaSV, HoTen, NgaySinh, GioiTinh, "
                + "DiaChi, SoDienThoai, MaLop, Email, Lop "
                + "FROM SinhVien";

        Connection conn = DBConnection.getConnection();

        if (conn == null) {
            JOptionPane.showMessageDialog(
                    this,
                    "Khong the ket noi SQL Server!"
            );
            return;
        }

        try (conn;
             PreparedStatement ps = conn.prepareStatement(sql);
             ResultSet rs = ps.executeQuery()) {

            while (rs.next()) {

                Object[] row = {
                    rs.getString("MaSV"),
                    rs.getString("HoTen"),
                    rs.getDate("NgaySinh"),
                    rs.getString("GioiTinh"),
                    rs.getString("DiaChi"),
                    rs.getString("SoDienThoai"),
                    rs.getString("MaLop"),
                    rs.getString("Email"),
                    rs.getString("Lop")
                };

                model.addRow(row);
            }

        } catch (SQLException e) {

            JOptionPane.showMessageDialog(
                    this,
                    "Loi tai du lieu: " + e.getMessage()
            );
        }
    }
    
private void themSinhVien() {

    String maSV = txtMaSV.getText().trim();
    String hoTen = txtHoTen.getText().trim();
    String ngaySinh = txtNgaySinh.getText().trim();
    String gioiTinh = txtGioiTinh.getText().trim();
    String diaChi = txtDiaChi.getText().trim();
    String sdt = txtSDT.getText().trim();
    String maLop = txtMaLop.getText().trim();
    String email = txtEmail.getText().trim();
    String lop = txtLop.getText().trim();

    // Kiem tra thong tin
    if (maSV.isEmpty() || hoTen.isEmpty()
            || ngaySinh.isEmpty() || maLop.isEmpty()) {

        JOptionPane.showMessageDialog(
                this,
                "Vui long nhap Ma SV, Ho ten, Ngay sinh va Ma lop!"
        );
        return;
    }
    // Kiem tra so dien thoai
if (!sdt.isEmpty() && !sdt.matches("[0-9]{10,11}")) {
    JOptionPane.showMessageDialog(
            this,
            "So dien thoai phai co 10-11 chu so!"
    );
    return;
}

// Kiem tra email
if (!email.isEmpty()
        && !email.matches("^[A-Za-z0-9+_.-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}$")) {

    JOptionPane.showMessageDialog(
            this,
            "Email khong hop le!"
    );
    return;
}

    String sql = "INSERT INTO SinhVien "
            + "(MaSV, HoTen, NgaySinh, GioiTinh, DiaChi, "
            + "SoDienThoai, MaLop, Email, Lop) "
            + "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)";

    try (Connection conn = DBConnection.getConnection();
         PreparedStatement ps = conn.prepareStatement(sql)) {

        ps.setString(1, maSV);
        ps.setString(2, hoTen);
        ps.setDate(3, Date.valueOf(ngaySinh));
        ps.setString(4, gioiTinh);
        ps.setString(5, diaChi);
        ps.setString(6, sdt);
        ps.setString(7, maLop);
        ps.setString(8, email);
        ps.setString(9, lop);

        ps.executeUpdate();

        JOptionPane.showMessageDialog(
                this,
                "Them sinh vien thanh cong!"
        );

        loadSinhVien();

    } catch (IllegalArgumentException e) {

        JOptionPane.showMessageDialog(
                this,
                "Ngay sinh khong hop le! Hay nhap theo dang yyyy-MM-dd."
        );

    } catch (SQLException e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi them sinh vien: " + e.getMessage()
        );
    }
}

private void suaSinhVien() {

    String maSV = txtMaSV.getText().trim();
    String hoTen = txtHoTen.getText().trim();
    String ngaySinh = txtNgaySinh.getText().trim();
    String gioiTinh = txtGioiTinh.getText().trim();
    String diaChi = txtDiaChi.getText().trim();
    String sdt = txtSDT.getText().trim();
    String maLop = txtMaLop.getText().trim();
    String email = txtEmail.getText().trim();
    String lop = txtLop.getText().trim();

    if (maSV.isEmpty() || hoTen.isEmpty()
            || ngaySinh.isEmpty() || maLop.isEmpty()) {

        JOptionPane.showMessageDialog(
                this,
                "Vui long chon sinh vien va nhap day du thong tin!"
        );
        return;
    }
    // Kiem tra so dien thoai
if (!sdt.isEmpty() && !sdt.matches("[0-9]{10,11}")) {
    JOptionPane.showMessageDialog(
            this,
            "So dien thoai phai co 10-11 chu so!"
    );
    return;
}

// Kiem tra email
if (!email.isEmpty()
        && !email.matches("^[A-Za-z0-9+_.-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}$")) {

    JOptionPane.showMessageDialog(
            this,
            "Email khong hop le!"
    );
    return;
}

    String sql = "UPDATE SinhVien SET "
            + "HoTen=?, NgaySinh=?, GioiTinh=?, DiaChi=?, "
            + "SoDienThoai=?, MaLop=?, Email=?, Lop=? "
            + "WHERE MaSV=?";

    try (Connection conn = DBConnection.getConnection();
         PreparedStatement ps = conn.prepareStatement(sql)) {

        ps.setString(1, hoTen);
        ps.setDate(2, Date.valueOf(ngaySinh));
        ps.setString(3, gioiTinh);
        ps.setString(4, diaChi);
        ps.setString(5, sdt);
        ps.setString(6, maLop);
        ps.setString(7, email);
        ps.setString(8, lop);
        ps.setString(9, maSV);

        int result = ps.executeUpdate();

        if (result > 0) {

            JOptionPane.showMessageDialog(
                    this,
                    "Cap nhat sinh vien thanh cong!"
            );

            loadSinhVien();

        } else {

            JOptionPane.showMessageDialog(
                    this,
                    "Khong tim thay sinh vien can sua!"
            );
        }

    } catch (IllegalArgumentException e) {

        JOptionPane.showMessageDialog(
                this,
                "Ngay sinh khong hop le! Dinh dang yyyy-MM-dd."
        );

    } catch (SQLException e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi sua sinh vien: " + e.getMessage()
        );
    }
}

private void xoaSinhVien() {

    int row = table.getSelectedRow();

    if (row < 0) {
        JOptionPane.showMessageDialog(
                this,
                "Vui long chon sinh vien can xoa!"
        );
        return;
    }

    String maSV = model.getValueAt(row, 0).toString();
    String hoTen = model.getValueAt(row, 1).toString();

    int confirm = JOptionPane.showConfirmDialog(
            this,
            "Ban co chac chan muon xoa sinh vien "
                    + hoTen + " (" + maSV + ")?",
            "Xac nhan xoa",
            JOptionPane.YES_NO_OPTION
    );

    if (confirm != JOptionPane.YES_OPTION) {
        return;
    }

    String sql = "DELETE FROM SinhVien WHERE MaSV = ?";

    try (Connection conn = DBConnection.getConnection();
         PreparedStatement ps = conn.prepareStatement(sql)) {

        ps.setString(1, maSV);

        int result = ps.executeUpdate();

        if (result > 0) {

            JOptionPane.showMessageDialog(
                    this,
                    "Xoa sinh vien thanh cong!"
            );

            loadSinhVien();

            // Xoa trang cac o nhap
            txtMaSV.setText("");
            txtHoTen.setText("");
            txtNgaySinh.setText("");
            txtGioiTinh.setText("");
            txtDiaChi.setText("");
            txtSDT.setText("");
            txtMaLop.setText("");
            txtEmail.setText("");
            txtLop.setText("");

        } else {

            JOptionPane.showMessageDialog(
                    this,
                    "Khong tim thay sinh vien can xoa!"
            );
        }

    } catch (SQLException e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi xoa sinh vien: " + e.getMessage()
        );
    }
}

private void timKiemSinhVien() {

    String tuKhoa = JOptionPane.showInputDialog(
            this,
            "Nhap ma sinh vien hoac ho ten can tim:"
    );

    if (tuKhoa == null) {
        return;
    }

    tuKhoa = tuKhoa.trim();

    if (tuKhoa.isEmpty()) {
        JOptionPane.showMessageDialog(
                this,
                "Vui long nhap tu khoa tim kiem!"
        );
        return;
    }

    String sql = "SELECT MaSV, HoTen, NgaySinh, GioiTinh, "
        + "DiaChi, SoDienThoai, MaLop, Email, Lop "
        + "FROM SinhVien "
        + "WHERE MaSV LIKE ? OR HoTen LIKE ? OR MaLop LIKE ?";

    try (Connection conn = DBConnection.getConnection();
         PreparedStatement ps = conn.prepareStatement(sql)) {

        ps.setString(1, "%" + tuKhoa + "%");
        ps.setString(2, "%" + tuKhoa + "%");
        ps.setString(3, "%" + tuKhoa + "%");

        try (ResultSet rs = ps.executeQuery()) {

            model.setRowCount(0);

            while (rs.next()) {

                Object[] row = {
                    rs.getString("MaSV"),
                    rs.getString("HoTen"),
                    rs.getDate("NgaySinh"),
                    rs.getString("GioiTinh"),
                    rs.getString("DiaChi"),
                    rs.getString("SoDienThoai"),
                    rs.getString("MaLop"),
                    rs.getString("Email"),
                    rs.getString("Lop")
                };

                model.addRow(row);
            }

            if (model.getRowCount() == 0) {
                JOptionPane.showMessageDialog(
                        this,
                        "Khong tim thay sinh vien!"
                );
            }
        }

    } catch (SQLException e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi tim kiem: " + e.getMessage()
        );
    }
}

private void lamMoi() {

    // Bo chon sinh vien tren bang
    table.clearSelection();

    // Xoa trang cac o nhap
    txtMaSV.setText("");
    txtHoTen.setText("");
    txtNgaySinh.setText("");
    txtGioiTinh.setText("");
    txtDiaChi.setText("");
    txtSDT.setText("");
    txtMaLop.setText("");
    txtEmail.setText("");
    txtLop.setText("");

    // Tai lai toan bo danh sach sinh vien
    loadSinhVien();

    JOptionPane.showMessageDialog(
            this,
            "Da lam moi du lieu!"
    );
}

private void xuatExcel() {

    JFileChooser chooser = new JFileChooser();
    chooser.setDialogTitle("Luu danh sach sinh vien");
    chooser.setSelectedFile(new File("DanhSachSinhVien.xlsx"));

    int result = chooser.showSaveDialog(this);

    if (result != JFileChooser.APPROVE_OPTION) {
        return;
    }

    File file = chooser.getSelectedFile();

    if (!file.getName().toLowerCase().endsWith(".xlsx")) {
        file = new File(file.getAbsolutePath() + ".xlsx");
    }

    try (Workbook workbook = new XSSFWorkbook()) {

        Sheet sheet = workbook.createSheet("Danh sach sinh vien");

        // Tao tieu de cot
        Row header = sheet.createRow(0);

        CellStyle headerStyle = workbook.createCellStyle();
        org.apache.poi.ss.usermodel.Font font =
                workbook.createFont();

        font.setBold(true);
        font.setColor(IndexedColors.WHITE.getIndex());

        headerStyle.setFont(font);
        headerStyle.setFillForegroundColor(
                IndexedColors.BLUE.getIndex()
        );
        headerStyle.setFillPattern(
                FillPatternType.SOLID_FOREGROUND
        );

        for (int col = 0; col < model.getColumnCount(); col++) {

            Cell cell = header.createCell(col);
            cell.setCellValue(model.getColumnName(col));
            cell.setCellStyle(headerStyle);
        }

        // Xuat du lieu sinh vien
        for (int row = 0; row < model.getRowCount(); row++) {

            Row excelRow = sheet.createRow(row + 1);

            for (int col = 0; col < model.getColumnCount(); col++) {

                Object value = model.getValueAt(row, col);

                excelRow.createCell(col).setCellValue(
                        value == null ? "" : value.toString()
                );
            }
        }

        // Tu dong dieu chinh do rong cot
        for (int col = 0; col < model.getColumnCount(); col++) {
            sheet.autoSizeColumn(col);
        }

        try (FileOutputStream output =
                new FileOutputStream(file)) {

            workbook.write(output);
        }

        JOptionPane.showMessageDialog(
                this,
                "Xuat Excel thanh cong!\n" + file.getAbsolutePath()
        );

    } catch (IOException e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi xuat Excel: " + e.getMessage()
        );
    }
}
private void nhapExcel() {

    JFileChooser chooser = new JFileChooser();
    chooser.setDialogTitle("Chon file Excel");

    int result = chooser.showOpenDialog(this);

    if (result != JFileChooser.APPROVE_OPTION) {
        return;
    }

    File file = chooser.getSelectedFile();

    try (Workbook workbook = new XSSFWorkbook(file)) {

        Sheet sheet = workbook.getSheetAt(0);

        int soLuong = 0;
        DataFormatter formatter = new DataFormatter();

        for (int i = 1; i <= sheet.getLastRowNum(); i++) {

            Row row = sheet.getRow(i);

            if (row == null) {
                continue;
            }

            String maSV = formatter.formatCellValue(row.getCell(0)).trim();
            String hoTen = formatter.formatCellValue(row.getCell(1)).trim();
            String ngaySinh = formatter.formatCellValue(row.getCell(2)).trim();
            String gioiTinh = formatter.formatCellValue(row.getCell(3)).trim();
            String diaChi = formatter.formatCellValue(row.getCell(4)).trim();
            String sdt = formatter.formatCellValue(row.getCell(5)).trim();
            String maLop = formatter.formatCellValue(row.getCell(6)).trim();
            String email = formatter.formatCellValue(row.getCell(7)).trim();
            String lop = formatter.formatCellValue(row.getCell(8)).trim();

            String sql = "INSERT INTO SinhVien "
                    + "(MaSV, HoTen, NgaySinh, GioiTinh, DiaChi, "
                    + "SoDienThoai, MaLop, Email, Lop) "
                    + "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)";

            try (Connection conn = DBConnection.getConnection();
                 PreparedStatement ps = conn.prepareStatement(sql)) {

                ps.setString(1, maSV);
                ps.setString(2, hoTen);
                ps.setDate(3, Date.valueOf(ngaySinh));
                ps.setString(4, gioiTinh);
                ps.setString(5, diaChi);
                ps.setString(6, sdt);
                ps.setString(7, maLop);
                ps.setString(8, email);
                ps.setString(9, lop);

                ps.executeUpdate();
                soLuong++;
            }
        }

        loadSinhVien();

        JOptionPane.showMessageDialog(
                this,
                "Nhap Excel thanh cong! So sinh vien: " + soLuong
        );

    } catch (Exception e) {

        JOptionPane.showMessageDialog(
                this,
                "Loi nhap Excel: " + e.getMessage()
        );
    }
}
    // Ham main
public static void main(String[] args) {

    SwingUtilities.invokeLater(() -> {

        try {
            UIManager.setLookAndFeel(
                    UIManager.getSystemLookAndFeelClassName()
            );
        } catch (Exception e) {
            e.printStackTrace();
        }

        new GiaoDienChinh().setVisible(true);
    });
}
}