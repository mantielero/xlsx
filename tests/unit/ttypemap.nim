## Unit tests for Phase 4.1 typed sheet mapping.

import std/[options, os, strutils, times]
import ../../src/xlsx

type Color = enum
  red
  green
  blue

xlType:
  type
    Person = object
      name {.xlColumn: "Full Name".}: string
      age: int
      score: float
      active: bool
      initial: char
      favorite: Color
      nickname: Option[string]
      born: DateTime
      seen: Time

    Pair = tuple
      label: string
      count: Option[int]

# Nim does not allow pragmas on tuple fields, so tuple headers can be renamed
# by providing an explicit `xlColumnName` overload.
proc xlColumnName*(T: typedesc[Pair], field: string): string =
  if field == "label": "Label" else: field

proc tempPath(name: string): string =
  getTempDir() / "xl-typemap-" & name & ".xlsx"

proc samplePerson(born: DateTime, nickname: Option[string]): Person =
  Person(
    name: "Áda",
    age: 36,
    score: 1.5,
    active: true,
    initial: 'A',
    favorite: green,
    nickname: nickname,
    born: born,
    seen: born.toTime())

proc testHeaderAndCellKinds() =
  let born = dateTime(2020, mJan, 2, 3, 4, 5, zone = utc())
  let data = toSheet(@[samplePerson(born, none(string))])
  doAssert data.header == @[
    "Full Name", "age", "score", "active", "initial", "favorite",
    "nickname", "born", "seen"]
  doAssert data.rows.len == 1
  let cells = data.rows[0]
  doAssert cells.len == data.header.len
  doAssert cells[0].value.kind == wckText
  doAssert cells[1].value.kind == wckNumber and cells[1].value.hasInteger
  doAssert cells[2].value.kind == wckNumber and not cells[2].value.hasInteger
  doAssert cells[3].value.kind == wckBoolean and cells[3].value.boolean
  doAssert cells[4].value.kind == wckText and cells[4].value.text == "A"
  doAssert cells[5].value.kind == wckText and cells[5].value.text == "green"
  doAssert cells[6].value.kind == wckEmpty
  doAssert cells[7].format.isSome
  doAssert cells[8].format.isSome
  let plain = toSheet(@[samplePerson(born, some("A"))], false)
  doAssert plain.header.len == 0
  doAssert plain.rows.len == 1
  doAssert plain.rows[0].len == cells.len
  doAssert plain.rows[0][6].value.kind == wckText

proc testRoundTrip() =
  let
    first = dateTime(2020, mJan, 2, 3, 4, 5, zone = utc())
    second = first + 1.days
    people = @[
      samplePerson(first, some("A")),
      Person(
        name: "Bob", age: 0, score: 0.0, active: false, initial: 'B',
        favorite: red, nickname: none(string), born: second,
        seen: second.toTime())]
  let path = tempPath("roundtrip")
  var writer = openStreamingWriter(path)
  writer.writeSheet(toSheet(people))
  writer.close()

  let reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  let loaded = fromSheet[Person](reader.sheet(0))
  doAssert loaded.len == people.len
  for index in 0 ..< people.len:
    let expected = people[index]
    let actual = loaded[index]
    doAssert actual.name == expected.name
    doAssert actual.age == expected.age
    doAssert actual.score == expected.score
    doAssert actual.active == expected.active
    doAssert actual.initial == expected.initial
    doAssert actual.favorite == expected.favorite
    doAssert actual.nickname == expected.nickname
    doAssert actual.born == expected.born
    doAssert actual.seen == expected.seen

proc testTupleRoundTrip() =
  var pairs: seq[Pair] = @[("one", some(7)), ("two", none(int))]
  let data = toSheet(pairs)
  doAssert data.header == @["Label", "count"]
  doAssert xlColumnName(typeof(pairs[0]), "label") == "Label"

  let path = tempPath("tuple")
  var writer = openStreamingWriter(path)
  writer.writeSheet(data)
  writer.close()

  let reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  let loaded = fromSheet[Pair](reader.sheet(0))
  doAssert loaded == pairs

proc testHeaderlessRead() =
  let path = tempPath("headerless")
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[textCell("x"), numberCell(2)])
  writer.close()

  let reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  let loaded = fromSheet[Pair](reader.sheet(0), false)
  doAssert loaded.len == 1
  doAssert loaded[0].label == "x"
  doAssert loaded[0].count == some(2)

proc testMissingColumn() =
  let path = tempPath("missing")
  var writer = openStreamingWriter(path)
  writer.writeRow(1, @[textCell("Label")])
  writer.close()

  let reader = openReader(path)
  defer:
    reader.close()
    removeFile(path)
  var raised = false
  try:
    discard fromSheet[Pair](reader.sheet(0))
  except XlsxTypeMapError as exc:
    raised = true
    doAssert "count" in exc.msg
  doAssert raised, "a missing header column must raise XlsxTypeMapError"

proc testEmptyCellXml() =
  let path = tempPath("empty")
  var writer = openStreamingWriter(
    path, options = XlsxWriteOptions(compression: false))
  writer.writeRow(1, @[textCell("A"), textCell("B")])
  writer.writeRow(2, @[emptyCell(), textCell("x")])
  writer.close()
  let xml = readFile(path)
  doAssert xml.contains("<c r=\"A2\"/>"), "empty cells must be self-closing"
  removeFile(path)

proc testDateRange() =
  var raised = false
  try:
    discard xlToCell(dateTime(1899, mDec, 31, zone = utc()))
  except XlsxTypeMapError:
    raised = true
  doAssert raised, "dates before 1900-01-01 must be rejected"

testHeaderAndCellKinds()
testRoundTrip()
testTupleRoundTrip()
testHeaderlessRead()
testMissingColumn()
testEmptyCellXml()
testDateRange()
