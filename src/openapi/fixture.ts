// An invented API definition document with the irregularities of hand-written cards.
export const CARD_YAML = `format: word-yaml/1
title: Library API Definition Card
front_matter:
  - table:
      - [Author, Date, Description]
      - [A. Writer, 01-02-2026, Add search]
content:
  - heading: Create Book API
    level: 1
  - table:
      - [{ text: API Definition Card, colspan: 5 }]
      - [{ text: <color=FFFFFF>API Name</color>, shade: 0F88A1 }, { text: Create Book, colspan: 4 }]
      - [API Description, { text: Adds a book., colspan: 4 }]
      - [End Point, { text: 'POST: https://[BaseURL]/api/library/v1/books/{Id}', colspan: 4 }]
      - [Sprint, { text: '-', colspan: 4 }]
      - [User Story, { text: UC_7, colspan: 4 }]
      - [{ text: HTTP Request Headers, colspan: 5 }]
      - [Element Name, Usage, Allowed Values, { text: Description, colspan: 2 }]
      - [Correlation-Id, O, string(UUID), { text: Tracks the request, colspan: 2 }]
      - [Accept-Language, O, "“ar-SA” (default)\\n\\n“en-US”", { text: Language, colspan: 2 }]
      - [Authorization, R, Bearer token, { text: User token, colspan: 2 }]
      - [{ text: Path Variables, colspan: 5 }]
      - [Element Name, { text: Data Type, colspan: 2 }, { text: Description, colspan: 2 }]
      - [id, { text: Integer($int 64), colspan: 2 }, { text: Shelf, colspan: 2 }]
      - [{ text: Request Elements, colspan: 5 }]
      - [Element, Data Type, Allowed Value, 'Usage\\*', Description]
      - [title, 'string(1,60)', '-', R, Title]
      - [price, 'decimal(20,2)', Greater than 0, 'R (Type = Paid)', '']
      - [kind, string, 'Paper, Audio', O, '']
      - [tags, 'list[string(10)]', '', O, '']
      - [authors, list, '', R, '']
      - ['authors/authors[i]', object, '', O, '']
      - ['authors/authors[i]/name', String, '', R, '']
      - ['Authors[i]/ born', DateTime, '', O, '']
      - [{ text: HTTP Response Headers, colspan: 5 }]
      - [Element Name, { text: Element Value, colspan: 4 }]
      - [Content-Type, { text: application/json; charset=UTF-8, colspan: 4 }]
      - [{ text: Response Elements, colspan: 5 }]
      - [Element, Data Type, Allowed Value, 'Usage\\*', Description]
      - [id, Integer($int64), '', R, Book id]
  - table:
      - [Sample Request]
      - ['{ “title”: "A", "price": 5, }']
      - [Sample Success Response]
      - ["< HTTP/1.1 201 Created\\n\\n{\\n\\n\\"id\\": 12\\n\\n}"]
  - table:
      - [{ text: Error Codes, colspan: 2 }]
      - [LIB:E400031, Title already exists]
      - [LIB:E000404, No such shelf]
  - heading: Export Books API
    level: 1
  - table:
      - [{ text: API Definition Card, colspan: 5 }]
      - [API Name, { text: Export Books, colspan: 4 }]
      - [End Point, { text: 'GET: https://[BaseURL]/api/library/v1/books/export', colspan: 4 }]
      - [{ text: Query Parameters, colspan: 5 }]
      - [Element, Data Type, Allowed Value, 'Usage\\*', Description]
      - [pageSize, Integer($int32), 1-100, O, Page size]
      - [{ text: HTTP Response Headers, colspan: 5 }]
      - [Content-Type, { text: application/vnd.ms-excel, colspan: 4 }]
      - [{ text: Response Elements, colspan: 5 }]
      - [file, file (XLSX), '', R, The books]
  - table:
      - [Sample Success Response]
      - ['{ "a": 1 "b": 2 }']
  - heading: Export Books Again API
    level: 1
  - table:
      - [{ text: API Definition Card, colspan: 5 }]
      - [API Name, { text: Export Books, colspan: 4 }]
      - [End Point, { text: 'GET: https://[BaseURL]/api/library/v1/books/export', colspan: 4 }]
  - heading: Glossary
    level: 1
  - paragraph: Shelf means a place for books.
`
