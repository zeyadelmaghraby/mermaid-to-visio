// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parse } from 'yaml'
import { readYaml } from '../wordyaml/model'
import { readWord } from '../wordyaml/read'
import { renderWord } from '../wordyaml/write'
import { hasCards } from './cards'
import { CARD_YAML } from './fixture'
import { cardsToOpenApi, isOpenApi, openApiToWord } from './openapi'
import { formatSample, readJson } from './sample'

const converted = cardsToOpenApi(readYaml(CARD_YAML)), api = parse(converted.yaml)

describe('API cards → OpenAPI', () => {
  it('recognises card documents only', () => {
    expect(hasCards(readYaml(CARD_YAML))).toBe(true)
    expect(hasCards(readYaml('content:\n  - table:\n      - [a, b]'))).toBe(false)
  })
  it('maps end point, parameters, security and body', () => {
    const post = api.paths['/api/library/v1/books/{Id}'].post
    expect(api.openapi).toBe('3.0.3')
    expect(post).toMatchObject({ operationId: 'createBook', summary: 'Create Book', tags: ['books'], 'x-user-story': 'UC_7', security: [{ bearerAuth: [] }] })
    expect(post.parameters).toEqual([
      { name: 'Correlation-Id', in: 'header', description: 'Tracks the request', schema: { type: 'string', format: 'uuid' } },
      { name: 'Accept-Language', in: 'header', description: 'Language', schema: { type: 'string', enum: ['ar-SA', 'en-US'], default: 'ar-SA' } },
      { name: 'Id', in: 'path', required: true, description: 'Shelf', schema: { type: 'integer', format: 'int64' } },
    ])
    const { schema, example } = post.requestBody.content['application/json']
    expect(schema.required).toEqual(['title', 'authors'])
    expect(schema.properties).toEqual({
      title: { type: 'string', minLength: 1, maxLength: 60, description: 'Title' },
      price: { type: 'number', minimum: 0, exclusiveMinimum: true, 'x-data-type': 'Decimal (20,2)', 'x-usage': 'R (Type = Paid)' },
      kind: { type: 'string', enum: ['Paper', 'Audio'] },
      tags: { type: 'array', items: { type: 'string', maxLength: 10 } },
      authors: { type: 'array', items: { type: 'object', 'x-usage': 'O', required: ['name'], properties: { name: { type: 'string' }, born: { type: 'string', format: 'date-time' } } } },
    })
    expect(example).toEqual({ title: 'A', price: 5 })
  })
  it('maps responses, error codes and downloads', () => {
    const { responses } = api.paths['/api/library/v1/books/{Id}'].post
    expect(Object.keys(responses)).toEqual(['201', '400', '404'])
    expect(responses['201'].content['application/json'].example).toEqual({ id: 12 })
    expect(responses['404']['x-error-codes']).toEqual([{ code: 'LIB:E000404', message: 'No such shelf' }])
    const get = api.paths['/api/library/v1/books/export'].get
    expect(get.parameters[0].schema).toEqual({ type: 'integer', format: 'int32', minimum: 1, maximum: 100 })
    expect(get.responses['200'].content['application/vnd.ms-excel'].schema).toMatchObject({ type: 'string', format: 'binary' })
  })
  it('keeps and reports what OpenAPI cannot hold', () => {
    expect(api['x-duplicate-operations']).toHaveLength(1)
    expect(api['x-appendix']).toHaveLength(2)
    expect(api['x-change-log']).toEqual([{ author: 'A. Writer', date: '01-02-2026', description: 'Add search' }])
    expect(converted.notices.join('\n')).toMatch(/missing comma or bracket; it was corrected[^]*already used by "Export Books"/)
    expect(converted.notices.join('\n')).toMatch(/"authors" is also written "Authors"/)
  })
})

describe('OpenAPI → Word', () => {
  it('rebuilds the cards, and Word → OpenAPI gives the same API again', async () => {
    const word = openApiToWord(converted.yaml)
    const { bytes } = await renderWord(word, null, 'layout.docx', { placement: 'auto', tableLook: 'auto' })
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'), lines = xml.split('</w:p>').map((line) => [...line.matchAll(/<w:t[^>]*>([^<]*)/g)].map((match) => match[1]).join(''))
    for (const text of ['UFS  |  LIBRARY MODULE', 'Library API Definition Card', 'Change Tracker', 'API Index', '1. Create Book API', '3. Export Books Again API', 'Glossary', 'Usage: R (Type = Paid)', 'HTTP/1.1 201 Created', '  &quot;id&quot;: 12'.replace(/&quot;/g, '"')]) expect(lines).toContain(text)
    const again = parse(cardsToOpenApi((await readWord(bytes, 'x.docx', { keepColors: true })).document).yaml)
    expect(again.paths).toEqual(api.paths)
    expect(again.components).toEqual(api.components)
    expect(again['x-change-log']).toEqual(api['x-change-log'])
  })
  it('reads ordinary OpenAPI files with references', () => {
    const source = 'openapi: 3.1.0\ninfo: { title: Pets, version: "2" }\npaths:\n  /pets:\n    parameters:\n      - $ref: "#/components/parameters/Page"\n    get:\n      operationId: listPets\n      responses:\n        "200":\n          description: ok\n          content:\n            application/json:\n              schema:\n                type: array\n                items: { $ref: "#/components/schemas/Pet" }\ncomponents:\n  parameters:\n    Page: { name: page, in: query, schema: { type: integer } }\n  schemas:\n    Pet: { type: object, required: [id], properties: { id: { type: integer }, friend: { $ref: "#/components/schemas/Pet" } } }\n'
    expect(isOpenApi(source)).toBe(true)
    const text = JSON.stringify(openApiToWord(source).content)
    expect(text).toContain('[i]/')
    expect(text).toContain('>page<')
  })
  it('explains files it cannot use', () => {
    expect(() => openApiToWord('swagger: "2.0"\npaths: {}')).toThrow(/Only OpenAPI 3/)
    expect(() => openApiToWord('openapi: 3.0.3\npaths: {}')).toThrow(/no operations/)
    expect(() => openApiToWord('openapi: 3.0.3\npaths:\n  /a:\n    get:\n      parameters:\n        - $ref: "#/nope"')).toThrow(/points to nothing/)
    expect(isOpenApi(CARD_YAML)).toBe(false)
  })
})

describe('samples', () => {
  it('lays out request, headers and JSON the same way every time', () => {
    expect(formatSample('< HTTP/1.1 200 Ok\n< Content-Type: Application/json\n{“a”: 50.0,\n"b":{},"c":[1,\n2],}')).toBe('HTTP/1.1 200 OK\nContent-Type: application/json\n\n{\n  "a": 50.0,\n  "b": {},\n  "c": [\n    1,\n    2\n  ]\n}')
    expect(formatSample('GET /a\n> Host: [BaseURL]')).toBe('GET /a\nHost: [BaseURL]')
  })
  it('repairs missing commas and brackets and says so', () => {
    expect(readJson('{"items":[{"a":1 "b":2},\n"total": 1}')).toEqual({ value: { items: [{ a: 1, b: 2 }], total: 1 }, repaired: true })
    expect(readJson('{"a": [1, 2], "b": null}').repaired).toBe(false)
  })
  it('refuses text it would have to guess', () => {
    expect(() => readJson('{"a": hello there}')).toThrow()
    expect(formatSample('{"a": hello there}')).toBe('{"a": hello there}')
  })
  it('keeps the spelling of numbers through YAML', () => {
    const word = readYaml(CARD_YAML.replace('"price": 5', '"price": 250.50, "big": 12345678901234567890')), { yaml } = cardsToOpenApi(word)
    expect(yaml).toContain('price: 250.50')
    const text = JSON.stringify(openApiToWord(yaml).content)
    expect(text).toContain('250.50')
    expect(text).toContain('12345678901234567890')
  })
})
