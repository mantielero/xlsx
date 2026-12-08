#====================================================================
#
#         Xl - Open XML Spreadsheet (Excel) Library for Nim
#               Copyright (c) Chen Kai-Hung, Ward
#
#====================================================================

# Example source: https://www.gemboxsoftware.com/spreadsheet/examples/c-sharp-create-write-excel-file/402

import std/sequtils
import xlsx/book/bookapi
import xlsx/core/styles

var workbook = newWorkbook("Skyscrapers")
let sheet = workbook.active

sheet["A1"] = "List of tallest buildings (2021):"

type
  Tower = object
    rank: int
    name, city, country: string
    metric: float
    imperial, floors, built: int

const
  titles = ["Rank", "Building", "City", "Country", "Metric", "Imperial",
            "Floors", "Built (Year)"]
  skyscrapers = @[
    Tower(rank: 1, name: "Burj Khalifa", city: "Dubai", country: "United Arab Emirates", metric: 828.0, imperial: 2717, floors: 163, built: 2010),
    Tower(rank: 2, name: "Shanghai Tower", city: "Shanghai", country: "China", metric: 632.0, imperial: 2073, floors: 128, built: 2015),
    Tower(rank: 3, name: "Abraj Al-Bait Clock Tower", city: "Mecca", country: "Saudi Arabia", metric: 601.0, imperial: 1971, floors: 120, built: 2012),
    Tower(rank: 4, name: "Ping An Finance Centre", city: "Shenzhen", country: "China", metric: 599.0, imperial: 1965, floors: 115, built: 2017),
    Tower(rank: 5, name: "Lotte World Tower", city: "Seoul", country: "South Korea", metric: 554.5, imperial: 1819, floors: 123, built: 2016),
    Tower(rank: 6, name: "One World Trade Center", city: "New York City", country: "United States", metric: 541.3, imperial: 1776, floors: 104, built: 2014),
    Tower(rank: 7, name: "Guangzhou CTF Finance Centre", city: "Guangzhou", country: "China", metric: 530.0, imperial: 1739, floors: 111, built: 2016),
    Tower(rank: 8, name: "Tianjin CTF Finance Centre", city: "Tianjin", country: "China", metric: 530.0, imperial: 1739, floors: 98, built: 2019),
    Tower(rank: 9, name: "China Zun", city: "Beijing", country: "China", metric: 528.0, imperial: 1732, floors: 108, built: 2018),
    Tower(rank: 10, name: "Taipei 101", city: "Taipei", country: "Taiwan", metric: 508.0, imperial: 1667, floors: 101, built: 2004),
    Tower(rank: 11, name: "Shanghai World Financial Center", city: "Shanghai", country: "China", metric: 492.0, imperial: 1614, floors: 101, built: 2008),
    Tower(rank: 12, name: "International Commerce Centre", city: "Hong Kong", country: "China", metric: 484.0, imperial: 1588, floors: 118, built: 2010),
    Tower(rank: 13, name: "Central Park Tower", city: "New York City", country: "United States", metric: 472.0, imperial: 1550, floors: 98, built: 2020),
    Tower(rank: 14, name: "Lakhta Center", city: "St. Petersburg", country: "Russia", metric: 462.0, imperial: 1516, floors: 86, built: 2019),
    Tower(rank: 15, name: "Landmark 81", city: "Ho Chi Minh City", country: "Vietnam", metric: 461.2, imperial: 1513, floors: 81, built: 2018),
    Tower(rank: 16, name: "Changsha IFS Tower T1", city: "Changsha", country: "China", metric: 452.1, imperial: 1483, floors: 88, built: 2018),
    Tower(rank: 17, name: "Petronas Tower 1", city: "Kuala Lumpur", country: "Malaysia", metric: 451.9, imperial: 1483, floors: 88, built: 1998),
    Tower(rank: 18, name: "Petronas Tower 2", city: "Kuala Lumpur", country: "Malaysia", metric: 451.9, imperial: 1483, floors: 88, built: 1998),
    Tower(rank: 19, name: "Zifeng Tower", city: "Nanjing", country: "China", metric: 450.0, imperial: 1476, floors: 89, built: 2010),
    Tower(rank: 20, name: "Suzhou IFS", city: "Suzhou", country: "China", metric: 450.0, imperial: 1476, floors: 98, built: 2019),
  ].toSeq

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
  sheet[r, 1] = row.rank
  sheet[r, 2] = row.name
  sheet[r, 3] = row.city
  sheet[r, 4] = row.country
  sheet[r, 5] = row.metric
  sheet[r, 6] = row.imperial
  sheet[r, 7] = row.floors
  sheet[r, 8] = row.built
  if i mod 2 == 0:  # alternate the row banding
    for col in 1 .. 8:
      sheet[r, col].style = cellStyle(Style(fill: solidFill("DDEBF7")))

workbook.save("skyscrapers.xlsx")  # write the workbook to disk
workbook.close()
