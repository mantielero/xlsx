#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://www.gemboxsoftware.com/spreadsheet/examples/c-sharp-create-write-excel-file/402

import xlsx/book/bookapi
import xlsx/core/styles

var workbook = newWorkbook("Skyscrapers")
let sheet = workbook.active

sheet["A1"] = "List of tallest buildings (2021):"

const
  titles = ["Rank", "Building", "City", "Country", "Metric", "Imperial",
            "Floors", "Built (Year)"]
  skyscrapers = [
    (1, "Burj Khalifa", "Dubai", "United Arab Emirates", 828.0, 2717, 163, 2010),
    (2, "Shanghai Tower", "Shanghai", "China", 632.0, 2073, 128, 2015),
    (3, "Abraj Al-Bait Clock Tower", "Mecca", "Saudi Arabia", 601.0, 1971, 120, 2012),
    (4, "Ping An Finance Centre", "Shenzhen", "China", 599.0, 1965, 115, 2017),
    (5, "Lotte World Tower", "Seoul", "South Korea", 554.5, 1819, 123, 2016),
    (6, "One World Trade Center", "New York City", "United States", 541.3, 1776, 104, 2014),
    (7, "Guangzhou CTF Finance Centre", "Guangzhou", "China", 530.0, 1739, 111, 2016),
    (7, "Tianjin CTF Finance Centre", "Tianjin", "China", 530.0, 1739, 98, 2019),
    (9, "China Zun", "Beijing", "China", 528.0, 1732, 108, 2018),
    (10, "Taipei 101", "Taipei", "Taiwan", 508.0, 1667, 101, 2004),
    (11, "Shanghai World Financial Center", "Shanghai", "China", 492.0, 1614, 101, 2008),
    (12, "International Commerce Centre", "Hong Kong", "China", 484.0, 1588, 118, 2010),
    (13, "Central Park Tower", "New York City", "United States", 472.0, 1550, 98, 2020),
    (14, "Lakhta Center", "St. Petersburg", "Russia", 462.0, 1516, 86, 2019),
    (15, "Landmark 81", "Ho Chi Minh City", "Vietnam", 461.2, 1513, 81, 2018),
    (16, "Changsha IFS Tower T1", "Changsha", "China", 452.1, 1483, 88, 2018),
    (17, "Petronas Tower 1", "Kuala Lumpur", "Malaysia", 451.9, 1483, 88, 1998),
    (17, "Petronas Tower 2", "Kuala Lumpur", "Malaysia", 451.9, 1483, 88, 1998),
    (19, "Zifeng Tower", "Nanjing", "China", 450.0, 1476, 89, 2010),
    (19, "Suzhou IFS", "Suzhou", "China", 450.0, 1476, 98, 2019)
  ]

# Column widths.
let widths = [8.0, 30.0, 16.0, 20.0, 9.0, 11.0, 9.0, 9.0]
for i, w in widths:
  sheet.col(i + 1).width = w

# Write the header row (row 3).
for i, title in titles:
  sheet[3, i + 1] = title

var headerFont = Font()
headerFont.name = "Calibri"
headerFont.size = 11.0
headerFont.hasBold = true
headerFont.bold = true
headerFont.color = initColor("FFFFFF")
var headerAlign = Alignment()
headerAlign.hasHorizontal = true
headerAlign.horizontal = haCenter
headerAlign.hasVertical = true
headerAlign.vertical = vcCenter
headerAlign.hasWrapText = true
headerAlign.wrapText = true
let medium = Side(style: bsMedium)
let headerStyle = cellStyle(Style(
  font: headerFont,
  fill: solidFill("ED7D31"),
  alignment: headerAlign,
  border: Border(left: medium, right: medium, top: medium, bottom: medium)))
for col in 1 .. 8:
  sheet[3, col].style = headerStyle

# Write the data rows with per-row banding.
for i, row in skyscrapers:
  let r = i + 4
  sheet[r, 1] = row[0]
  sheet[r, 2] = row[1]
  sheet[r, 3] = row[2]
  sheet[r, 4] = row[3]
  sheet[r, 5] = row[4]
  sheet[r, 6] = row[5]
  sheet[r, 7] = row[6]
  sheet[r, 8] = row[7]
  if i mod 2 == 0:
    for col in 1 .. 8:
      sheet[r, col].style = cellStyle(Style(fill: solidFill("DDEBF7")))

workbook.save("skyscrapers.xlsx")
workbook.close()
