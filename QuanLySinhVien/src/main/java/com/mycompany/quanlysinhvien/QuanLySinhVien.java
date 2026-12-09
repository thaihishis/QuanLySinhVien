package com.mycompany.quanlysinhvien;

import java.sql.Connection;

public class QuanLySinhVien {

    public static void main(String[] args) {

        System.out.println("PHAN MEM QUAN LY SINH VIEN");

        Connection conn = DBConnection.getConnection();

        if (conn != null) {
            System.out.println("Database DoAnJava da san sang!");

            try {
                conn.close();
            } catch (Exception e) {
                e.printStackTrace();
            }
        }
    }
}