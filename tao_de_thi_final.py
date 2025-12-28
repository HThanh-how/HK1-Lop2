#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from docx import Document
import random
import shutil
import re

def copy_document(source, dest):
    shutil.copy(source, dest)
    return Document(dest)

def tao_de_toan_moi(so_de):
    source_file = "Đề ôn thi học kì 1 môn Toán.docx"
    dest_file = f"Đề Toán số {so_de}.docx"
    
    doc = copy_document(source_file, dest_file)
    
    random.seed(so_de)
    
    so1_cau1a = random.randint(30, 70)
    so2_cau1a = random.randint(30, 70)
    tong = so1_cau1a + so2_cau1a
    dap_an_cau1a = [tong, tong - random.randint(5, 15), tong + random.randint(5, 15), tong - random.randint(10, 20)]
    random.shuffle(dap_an_cau1a)
    
    so1_cau1b = random.randint(10, 25)
    so2_cau1b = random.randint(3, min(so1_cau1b - 1, 12))
    hieu = so1_cau1b - so2_cau1b
    dap_an_cau1b = [f"{hieu} l", f"{hieu - 1} l", f"{hieu + 1} l", f"{hieu + 2} l"]
    random.shuffle(dap_an_cau1b)
    
    so_lien_sau = random.randint(60, 80)
    dap_an_cau2a = [so_lien_sau + 1, so_lien_sau + random.randint(5, 15), so_lien_sau + random.randint(2, 4), so_lien_sau + random.randint(10, 20)]
    random.shuffle(dap_an_cau2a)
    
    day_so = sorted([random.randint(20, 60) for _ in range(4)])
    day_so_sai1 = sorted(day_so, reverse=True)
    day_so_sai2 = day_so[:2] + sorted(day_so[2:], reverse=True)
    day_so_sai3 = day_so[1:] + [day_so[0]]
    dap_an_cau2b = [day_so, day_so_sai1, day_so_sai2, day_so_sai3]
    random.shuffle(dap_an_cau2b)
    
    dm_value = random.randint(3, 8)
    cm_value = dm_value * 10
    dap_an_cau3a = [cm_value, dm_value, cm_value // 2, 1]
    random.shuffle(dap_an_cau3a)
    
    gio_24 = random.randint(13, 23)
    gio_chieu = gio_24 - 12
    dap_an_cau5 = [f"{gio_chieu} giờ chiều", f"{gio_chieu + 1} giờ chiều", f"{gio_chieu - 1} giờ chiều", f"{gio_chieu + 2} giờ chiều"]
    random.shuffle(dap_an_cau5)
    
    so_but_vang = random.randint(1, 4)
    so_but_do = random.randint(2, 5)
    
    so1_cau7 = random.randint(30, 60)
    so2_cau7 = random.randint(5, 20)
    so3_cau7 = random.randint(30, 60)
    so4_cau7 = random.randint(5, 20)
    so5_cau7 = random.randint(40, 70)
    so6_cau7 = random.randint(20, min(so5_cau7 - 1, 50))
    so7_cau7 = random.randint(40, 70)
    so8_cau7 = random.randint(20, min(so7_cau7 - 1, 50))
    
    thang = random.randint(1, 12)
    
    so1_cau9 = random.randint(20, 50)
    so2_cau9 = random.randint(10, 30)
    
    tong_cau10 = random.randint(12, 18)
    
    replacements = []
    
    for para in doc.paragraphs:
        text = para.text
        
        if "Tổng của các số hạng 46 và 49" in text:
            replacements.append(("46 và 49", f"{so1_cau1a} và {so2_cau1a}"))
        if "13 l - 4 l" in text:
            replacements.append(("13 l - 4 l", f"{so1_cau1b} l - {so2_cau1b} l"))
        if "Số liền sau của 69" in text:
            replacements.append(("69", str(so_lien_sau)))
        if "51, 34, 49, 23" in text:
            replacements.append(("51, 34, 49, 23", ", ".join(map(str, dap_an_cau2b[0]))))
            replacements.append(("51, 49, 34, 23", ", ".join(map(str, dap_an_cau2b[1]))))
            replacements.append(("23, 34, 49, 51", ", ".join(map(str, dap_an_cau2b[2]))))
            replacements.append(("23, 49, 34, 51", ", ".join(map(str, dap_an_cau2b[3]))))
        if "5 dm = ………cm" in text:
            replacements.append(("5 dm", f"{dm_value} dm"))
        if "17 giờ còn được gọi là" in text:
            replacements.append(("17 giờ", f"{gio_24} giờ"))
        if "Trong hộp có 2 chiếc bút màu vàng, 3 chiếc bút màu đỏ" in text:
            replacements.append(("2 chiếc bút màu vàng", f"{so_but_vang} chiếc bút màu vàng"))
            replacements.append(("3 chiếc bút màu đỏ", f"{so_but_do} chiếc bút màu đỏ"))
        if "48 + 9" in text and "34 + 58" in text:
            replacements.append(("48 + 9", f"{so1_cau7} + {so2_cau7}"))
            replacements.append(("34 + 58", f"{so3_cau7} + {so4_cau7}"))
            replacements.append(("52 - 7", f"{so5_cau7} - {so6_cau7}"))
            replacements.append(("83 – 56", f"{so7_cau7} – {so8_cau7}"))
        if "Xem tờ lịch tháng 3" in text:
            replacements.append(("tháng 3", f"tháng {thang}"))
        if "Tháng 3 có" in text and "ngày thứ bảy" in text:
            replacements.append(("Tháng 3", f"Tháng {thang}"))
        if "Chị hái được 39 quả xoài" in text:
            replacements.append(("39 quả xoài", f"{so1_cau9} quả xoài"))
            replacements.append(("13 quả xoài", f"{so2_cau9} quả xoài"))
        if "tổng là 14" in text:
            replacements.append(("tổng là 14", f"tổng là {tong_cau10}"))
    
    replacements.extend([
        ("\t•\t95", f"\t•\t{dap_an_cau1a[0]}"),
        ("B. 58", f"B. {dap_an_cau1a[1]}"),
        ("C. 75", f"C. {dap_an_cau1a[2]}"),
        ("D. 85", f"D. {dap_an_cau1a[3]}"),
        ("A. 7 l", f"A. {dap_an_cau1b[0]}"),
        ("B. 6 l", f"B. {dap_an_cau1b[1]}"),
        ("C. 8 l", f"C. {dap_an_cau1b[2]}"),
        ("D. 9 l", f"D. {dap_an_cau1b[3]}"),
        ("A. 78", f"A. {dap_an_cau2a[0]}"),
        ("B. 80", f"B. {dap_an_cau2a[1]}"),
        ("C. 70", f"C. {dap_an_cau2a[2]}"),
        ("D. 88", f"D. {dap_an_cau2a[3]}"),
        ("\t•\t50", f"\t•\t{dap_an_cau3a[0]}"),
        ("B. 5", f"B. {dap_an_cau3a[1]}"),
        ("C. 10", f"C. {dap_an_cau3a[2]}"),
        ("D. 1", f"D. {dap_an_cau3a[3]}"),
        ("A. 1 giờ chiều", f"A. {dap_an_cau5[0]}"),
        ("B. 2 giờ chiều", f"B. {dap_an_cau5[1]}"),
        ("C. 3 giờ chiều", f"C. {dap_an_cau5[2]}"),
        ("D. 5 giờ chiều", f"D. {dap_an_cau5[3]}"),
    ])
    
    for para in doc.paragraphs:
        for old, new in replacements:
            if old in para.text:
                para.text = para.text.replace(old, new)
    
    doc.save(dest_file)
    print(f"Đã tạo {dest_file}")

def tao_de_tieng_viet_moi(so_de):
    source_file = "Đề ôn thi học kì 1 môn Tiếng Việt.docx"
    dest_file = f"Đề Tiếng Việt số {so_de}.docx"
    
    doc = copy_document(source_file, dest_file)
    doc.save(dest_file)
    print(f"Đã tạo {dest_file}")

if __name__ == "__main__":
    print("Đang tạo 10 đề Toán và 10 đề Tiếng Việt...")
    for i in range(1, 11):
        tao_de_toan_moi(i)
        tao_de_tieng_viet_moi(i)
    print("Hoàn thành!")

