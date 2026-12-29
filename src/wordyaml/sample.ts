export const YAML_SAMPLE = `format: word-yaml/1
title: Sample document
fields:
  author: Your name
content:
  - heading: Introduction
    level: 1
  - paragraph: Write text here. Use **bold**, *italic* and [links](https://example.com).
  - list:
      - First point
      - text: Second point
        list:
          - A detail
    type: bullet
  - heading: Fields
    level: 2
  - table:
      - [Field, Type, Description]
      - [Id, bigint, Primary key]
      - [Name, nvarchar(250), Display name]
    header_rows: 1
    widths: [25, 25, 50]
`
