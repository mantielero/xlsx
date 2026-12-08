## Workbook document properties (ECMA-376 / OPC `docProps`).
##
## Covers the Dublin Core core properties (`docProps/core.xml`) and the extended
## application properties (`docProps/app.xml`), plus custom properties
## (`docProps/custom.xml`). Dates are `DateTime` values here; ISO-8601 rendering
## is the writer's job.
##
## This module only defines the data model; parsing and serialization live in the
## reader and writer.

import std/times

type
  DocPropertyKind* = enum
    ## The XML Schema type of a custom property value.
    dpText       ## `vt:lpstr` / `vt:lpwstr`
    dpNumber     ## `vt:r8` (and other numeric types)
    dpBoolean    ## `vt:bool`
    dpDate       ## `vt:date` / `vt:filetime`

  CustomProperty* = object
    ## One `<property>` in `docProps/custom.xml`.
    name*: string
    kind*: DocPropertyKind
    text*: string
      ## Raw value as text (dates in ISO-8601 form).
    number*: float
      ## Numeric value when `kind == dpNumber`.
    boolean*: bool
      ## Boolean value when `kind == dpBoolean`.

  DocProperties* = object
    ## Core and extended properties of a workbook. Field names follow the
    ## `docProps/core.xml` and `docProps/app.xml` element names.
    title*: string              ## `dc:title`.
    subject*: string            ## `dc:subject`.
    creator*: string            ## `dc:creator`.
    keywords*: string           ## `cp:keywords`.
    description*: string        ## `dc:description`.
    lastModifiedBy*: string     ## `cp:lastModifiedBy`.
    category*: string           ## `cp:category`.
    contentStatus*: string      ## `cp:contentStatus`.
    revision*: string           ## `cp:revision` (text; not always numeric).
    created*: DateTime
      ## `dcterms:created`; only meaningful when `hasCreated` is set.
    modified*: DateTime
      ## `dcterms:modified`; only meaningful when `hasModified` is set.
    hasCreated*: bool
    hasModified*: bool
    application*: string        ## `Application` in `app.xml`.
    manager*: string            ## `Manager` in `app.xml`.
    company*: string            ## `Company` in `app.xml`.
    custom*: seq[CustomProperty]
    touched*: bool
      ## Editor hint: whether a field changed and core/app must be rewritten.
