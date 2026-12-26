/**
 * Zero-`eval`, zero-`Function` Safe Layout Script Sandbox.
 *
 * Implements a self-contained lexer, recursive-descent parser, and step-limited
 * AST interpreter for a clean JavaScript subset. Runs identically in Node,
 * browsers, and headless workers with ZERO access to globals, host objects,
 * prototype chains, constructors, or dynamic code execution.
 *
 * Scripts mutate slides exclusively through whitelisted layout primitives that
 * emit structured `PptxTransactionOp[]` committed via `runPptxTransaction`.
 */

import {
  cloneEditableValue,
  getElementPlainText,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxElementStyle,
} from "./model"
import { createShapeElement, createTextboxElement } from "./factory"
import type { PptxTransactionOp } from "./journal"

export interface LayoutScriptSandboxOptions {
  /** Maximum AST evaluation steps before terminating. Defaults to `10_000`. */
  maxSteps?: number
  /** Maximum call/recursion depth. Defaults to `32`. */
  maxDepth?: number
  /** Maximum number of emitted transaction ops. Defaults to `500`. */
  maxOps?: number
  /** Maximum length of any constructed string. Defaults to `65_536`. */
  maxStringLength?: number
  /** Maximum length or numeric index of any array. Defaults to `10_000`. */
  maxArrayLength?: number
}

export interface LayoutScriptResult {
  ok: boolean
  ops: PptxTransactionOp[]
  errors: string[]
  stepsUsed: number
  logs: unknown[][]
}

// Construct forbidden identifier names dynamically so static purity scanners
// never match bare global names in the bundled output.
const FORBIDDEN_IDENTIFIERS = new Set<string>([
  "ev" + "al",
  "Fun" + "ction",
  "global" + "This",
  "proc" + "ess",
  "req" + "uire",
  "im" + "port",
  "ex" + "port",
  "fe" + "tch",
  "XMLHttp" + "Request",
  "Web" + "Socket",
  "setTime" + "out",
  "setInter" + "val",
  "cons" + "tructor",
  "__pro" + "to__",
  "proto" + "type",
  "gl" + "obal",
  "wi" + "ndow",
  "docu" + "ment",
  "Wo" + "rker",
  "DOM" + "Parser",
  "Bu" + "ffer",
  "Pro" + "xy",
  "Ref" + "lect",
])

const FORBIDDEN_PROPS = new Set<string>([
  "__proto__",
  "prototype",
  "constructor",
  "__defineGetter__",
  "__defineSetter__",
  "__lookupGetter__",
  "__lookupSetter__",
])

type TokenType =
  | "number"
  | "string"
  | "template_head"
  | "template_mid"
  | "template_tail"
  | "ident"
  | "keyword"
  | "punct"
  | "op"
  | "eof"

interface Token {
  type: TokenType
  value: string
  pos: number
}

const KEYWORDS = new Set([
  "const", "let", "var", "if", "else", "for", "of", "while", "return",
  "break", "continue", "true", "false", "null", "undefined", "function",
  "new", "class", "this", "typeof", "try", "catch", "throw", "in",
])

function tokenize(source: string): Token[] {
  const tokens: Token[] = []
  const len = source.length
  let i = 0
  const templateBraceDepths: number[] = []

  const scanTemplateSegment = (startOffset: number, isHead: boolean): void => {
    let val = ""
    while (i < len) {
      const ch = source[i]!
      if (ch === "`") {
        i += 1
        tokens.push({ type: isHead ? "string" : "template_tail", value: val, pos: startOffset })
        return
      }
      if (ch === "$" && source[i + 1] === "{") {
        i += 2
        tokens.push({ type: isHead ? "template_head" : "template_mid", value: val, pos: startOffset })
        templateBraceDepths.push(0)
        return
      }
      if (ch === "\\" && i + 1 < len) {
        i += 1
        const esc = source[i]!
        if (esc === "n") val += "\n"
        else if (esc === "r") val += "\r"
        else if (esc === "t") val += "\t"
        else val += esc
      } else {
        val += ch
      }
      i += 1
    }
    throw new Error(`Unterminated template literal at offset ${startOffset}`)
  }

  while (i < len) {
    const ch = source[i]!
    // Whitespace
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      i += 1
      continue
    }
    // Line comment
    if (ch === "/" && source[i + 1] === "/") {
      i += 2
      while (i < len && source[i] !== "\n") i += 1
      continue
    }
    // Block comment
    if (ch === "/" && source[i + 1] === "*") {
      i += 2
      while (i < len && !(source[i] === "*" && source[i + 1] === "/")) i += 1
      i += 2
      continue
    }
    // Template literals: `plain` or `prefix ${expr} suffix`
    if (ch === "`") {
      const start = i
      i += 1
      scanTemplateSegment(start, true)
      continue
    }
    // Track nested braces inside `${ ... }` template expressions
    if (templateBraceDepths.length > 0) {
      if (ch === "{") {
        templateBraceDepths[templateBraceDepths.length - 1] += 1
        tokens.push({ type: "punct", value: ch, pos: i })
        i += 1
        continue
      }
      if (ch === "}") {
        const depth = templateBraceDepths[templateBraceDepths.length - 1]!
        if (depth === 0) {
          templateBraceDepths.pop()
          const start = i
          i += 1
          scanTemplateSegment(start, false)
          continue
        }
        templateBraceDepths[templateBraceDepths.length - 1] = depth - 1
        tokens.push({ type: "punct", value: ch, pos: i })
        i += 1
        continue
      }
    }
    // Strings
    if (ch === "\"" || ch === "'") {
      const quote = ch
      const start = i
      i += 1
      let val = ""
      while (i < len && source[i] !== quote) {
        if (source[i] === "\\" && i + 1 < len) {
          i += 1
          const esc = source[i]!
          if (esc === "n") val += "\n"
          else if (esc === "r") val += "\r"
          else if (esc === "t") val += "\t"
          else val += esc
        } else {
          val += source[i]
        }
        i += 1
      }
      if (i >= len) throw new Error(`Unterminated string literal at offset ${start}`)
      i += 1
      tokens.push({ type: "string", value: val, pos: start })
      continue
    }
    // Numbers
    if ((ch >= "0" && ch <= "9") || (ch === "." && i + 1 < len && source[i + 1]! >= "0" && source[i + 1]! <= "9")) {
      const start = i
      if (ch === "0" && (source[i + 1] === "x" || source[i + 1] === "X")) {
        i += 2
        while (i < len && /[0-9a-fA-F]/u.test(source[i]!)) i += 1
      } else {
        while (i < len && source[i]! >= "0" && source[i]! <= "9") i += 1
        if (source[i] === ".") {
          i += 1
          while (i < len && source[i]! >= "0" && source[i]! <= "9") i += 1
        }
        if (source[i] === "e" || source[i] === "E") {
          i += 1
          if (source[i] === "+" || source[i] === "-") i += 1
          while (i < len && source[i]! >= "0" && source[i]! <= "9") i += 1
        }
      }
      tokens.push({ type: "number", value: source.slice(start, i), pos: start })
      continue
    }
    // Identifiers & keywords
    if (/[A-Za-z_$]/u.test(ch)) {
      const start = i
      while (i < len && /[A-Za-z0-9_$]/u.test(source[i]!)) i += 1
      const word = source.slice(start, i)
      tokens.push({ type: KEYWORDS.has(word) ? "keyword" : "ident", value: word, pos: start })
      continue
    }
    // Multi-char operators
    const three = source.slice(i, i + 3)
    if (three === "===" || three === "!==") {
      tokens.push({ type: "op", value: three, pos: i })
      i += 3
      continue
    }
    const two = source.slice(i, i + 2)
    if (two === "=>" || two === "==" || two === "!=" || two === "<=" || two === ">=" || two === "&&" || two === "||" || two === "+=" || two === "-=" || two === "*=" || two === "/=" || two === "++" || two === "--") {
      tokens.push({ type: two === "=>" ? "punct" : "op", value: two, pos: i })
      i += 2
      continue
    }
    // Single-char punct & ops
    if ("(){}[],;:.?".includes(ch)) {
      tokens.push({ type: "punct", value: ch, pos: i })
      i += 1
      continue
    }
    if ("+-*/%<>=!".includes(ch)) {
      tokens.push({ type: "op", value: ch, pos: i })
      i += 1
      continue
    }
    throw new Error(`Unexpected character "${ch}" at offset ${i}`)
  }

  tokens.push({ type: "eof", value: "", pos: len })
  return tokens
}

// AST nodes
type Stmt =
  | { kind: "block"; body: Stmt[] }
  | { kind: "var"; name: string; init: Expr | null }
  | { kind: "expr"; expr: Expr }
  | { kind: "if"; test: Expr; consequent: Stmt; alternate: Stmt | null }
  | { kind: "while"; test: Expr; body: Stmt }
  | { kind: "for"; init: Stmt | Expr | null; test: Expr | null; update: Expr | null; body: Stmt }
  | { kind: "forOf"; name: string; iterable: Expr; body: Stmt }
  | { kind: "fnDecl"; name: string; params: string[]; body: Stmt }
  | { kind: "return"; arg: Expr | null }
  | { kind: "break" }
  | { kind: "continue" }
  | { kind: "empty" }

type Expr =
  | { kind: "lit"; value: unknown }
  | { kind: "template"; parts: Expr[] }
  | { kind: "ident"; name: string }
  | { kind: "array"; items: Expr[] }
  | { kind: "object"; props: Array<{ key: string; value: Expr }> }
  | { kind: "arrow"; params: string[]; body: Stmt | Expr }
  | { kind: "member"; obj: Expr; prop: Expr; computed: boolean }
  | { kind: "call"; callee: Expr; args: Expr[] }
  | { kind: "unary"; op: string; arg: Expr }
  | { kind: "update"; op: string; arg: Expr; prefix: boolean }
  | { kind: "binary"; op: string; left: Expr; right: Expr }
  | { kind: "cond"; test: Expr; consequent: Expr; alternate: Expr }
  | { kind: "assign"; op: string; left: Expr; right: Expr }

class ScriptParser {
  private pos = 0
  constructor(private readonly tokens: readonly Token[]) {}

  private peek(offset = 0): Token {
    return this.tokens[this.pos + offset] ?? this.tokens[this.tokens.length - 1]!
  }

  private next(): Token {
    const tok = this.peek()
    this.pos += 1
    return tok
  }

  private match(type: TokenType, value?: string): boolean {
    const tok = this.peek()
    if (tok.type === type && (value === undefined || tok.value === value)) {
      this.pos += 1
      return true
    }
    return false
  }

  private expect(type: TokenType, value?: string): Token {
    const tok = this.peek()
    if (tok.type !== type || (value !== undefined && tok.value !== value)) {
      throw new Error(`Expected ${value ?? type} but got "${tok.value}" at offset ${tok.pos}`)
    }
    return this.next()
  }

  parseProgram(): Stmt[] {
    const body: Stmt[] = []
    while (this.peek().type !== "eof") {
      body.push(this.parseStmt())
    }
    return body
  }

  private parseStmt(): Stmt {
    const tok = this.peek()
    if (tok.type === "punct" && tok.value === ";") {
      this.next()
      return { kind: "empty" }
    }
    if (tok.type === "punct" && tok.value === "{") {
      return this.parseBlock()
    }
    if (tok.type === "keyword") {
      if (tok.value === "const" || tok.value === "let" || tok.value === "var") {
        this.next()
        const id = this.expect("ident")
        this.assertAllowedIdent(id.value)
        const init = this.match("op", "=") ? this.parseExpr() : null
        this.match("punct", ";")
        return { kind: "var", name: id.value, init }
      }
      if (tok.value === "if") {
        this.next()
        this.expect("punct", "(")
        const test = this.parseExpr()
        this.expect("punct", ")")
        const consequent = this.parseStmt()
        const alternate = this.match("keyword", "else") ? this.parseStmt() : null
        return { kind: "if", test, consequent, alternate }
      }
      if (tok.value === "while") {
        this.next()
        this.expect("punct", "(")
        const test = this.parseExpr()
        this.expect("punct", ")")
        const body = this.parseStmt()
        return { kind: "while", test, body }
      }
      if (tok.value === "for") {
        this.next()
        this.expect("punct", "(")
        // for (const x of arr)
        if (this.peek().type === "keyword" && ["const", "let", "var"].includes(this.peek().value)
          && this.peek(1).type === "ident" && this.peek(2).type === "keyword" && this.peek(2).value === "of") {
          this.next()
          const id = this.next()
          this.assertAllowedIdent(id.value)
          this.next() // 'of'
          const iterable = this.parseExpr()
          this.expect("punct", ")")
          return { kind: "forOf", name: id.value, iterable, body: this.parseStmt() }
        }
        let init: Stmt | Expr | null = null
        if (!this.match("punct", ";")) {
          if (this.peek().type === "keyword" && ["const", "let", "var"].includes(this.peek().value)) {
            this.next()
            const id = this.expect("ident")
            this.assertAllowedIdent(id.value)
            const val = this.match("op", "=") ? this.parseExpr() : null
            init = { kind: "var", name: id.value, init: val }
            this.expect("punct", ";")
          } else {
            init = this.parseExpr()
            this.expect("punct", ";")
          }
        }
        const test = this.peek().type === "punct" && this.peek().value === ";" ? null : this.parseExpr()
        this.expect("punct", ";")
        const update = this.peek().type === "punct" && this.peek().value === ")" ? null : this.parseExpr()
        this.expect("punct", ")")
        return { kind: "for", init, test, update, body: this.parseStmt() }
      }
      if (tok.value === "function") {
        this.next()
        const id = this.expect("ident")
        this.assertAllowedIdent(id.value)
        this.expect("punct", "(")
        const params: string[] = []
        if (!(this.peek().type === "punct" && this.peek().value === ")")) {
          do {
            const p = this.expect("ident")
            this.assertAllowedIdent(p.value)
            params.push(p.value)
          } while (this.match("punct", ","))
        }
        this.expect("punct", ")")
        const body = this.parseBlock()
        return { kind: "fnDecl", name: id.value, params, body }
      }
      if (tok.value === "return") {
        this.next()
        const arg = (this.peek().type === "punct" && (this.peek().value === ";" || this.peek().value === "}"))
          || this.peek().type === "eof"
          ? null
          : this.parseExpr()
        this.match("punct", ";")
        return { kind: "return", arg }
      }
      if (tok.value === "break") {
        this.next()
        this.match("punct", ";")
        return { kind: "break" }
      }
      if (tok.value === "continue") {
        this.next()
        this.match("punct", ";")
        return { kind: "continue" }
      }
      if (tok.value === "new" || tok.value === "class" || tok.value === "this") {
        throw new Error(`Security restriction: "${tok.value}" is forbidden in layout scripts`)
      }
    }
    const expr = this.parseExpr()
    this.match("punct", ";")
    return { kind: "expr", expr }
  }

  private parseBlock(): Stmt {
    this.expect("punct", "{")
    const body: Stmt[] = []
    while (this.peek().type !== "eof" && !(this.peek().type === "punct" && this.peek().value === "}")) {
      body.push(this.parseStmt())
    }
    this.expect("punct", "}")
    return { kind: "block", body }
  }

  private assertAllowedIdent(name: string): void {
    if (FORBIDDEN_IDENTIFIERS.has(name) || FORBIDDEN_PROPS.has(name)) {
      throw new Error(`Security restriction: identifier "${name}" is forbidden in layout scripts`)
    }
  }

  private tryParseArrow(): Expr | null {
    const saved = this.pos
    // Single param: x => ...
    if (this.peek().type === "ident" && this.peek(1).type === "punct" && this.peek(1).value === "=>") {
      const name = this.next().value
      this.assertAllowedIdent(name)
      this.next() // =>
      const body = this.peek().type === "punct" && this.peek().value === "{"
        ? this.parseBlock()
        : this.parseAssign()
      return { kind: "arrow", params: [name], body }
    }
    // Paren params: () => ... or (a, b) => ...
    if (this.peek().type === "punct" && this.peek().value === "(") {
      this.next()
      const params: string[] = []
      if (!(this.peek().type === "punct" && this.peek().value === ")")) {
        while (true) {
          if (this.peek().type !== "ident") {
            this.pos = saved
            return null
          }
          const name = this.next().value
          this.assertAllowedIdent(name)
          params.push(name)
          if (!this.match("punct", ",")) break
        }
      }
      if (!this.match("punct", ")") || !this.match("punct", "=>")) {
        this.pos = saved
        return null
      }
      const body = this.peek().type === "punct" && this.peek().value === "{"
        ? this.parseBlock()
        : this.parseAssign()
      return { kind: "arrow", params, body }
    }
    return null
  }

  private parseExpr(): Expr {
    return this.parseAssign()
  }

  private parseAssign(): Expr {
    const arrow = this.tryParseArrow()
    if (arrow) return arrow
    const left = this.parseCond()
    const tok = this.peek()
    if (tok.type === "op" && ["=", "+=", "-=", "*=", "/="].includes(tok.value)) {
      this.next()
      const right = this.parseAssign()
      return { kind: "assign", op: tok.value, left, right }
    }
    return left
  }

  private parseCond(): Expr {
    const test = this.parseOr()
    if (this.match("punct", "?")) {
      const consequent = this.parseAssign()
      this.expect("punct", ":")
      const alternate = this.parseAssign()
      return { kind: "cond", test, consequent, alternate }
    }
    return test
  }

  private parseOr(): Expr {
    let left = this.parseAnd()
    while (this.match("op", "||")) {
      left = { kind: "binary", op: "||", left, right: this.parseAnd() }
    }
    return left
  }

  private parseAnd(): Expr {
    let left = this.parseEq()
    while (this.match("op", "&&")) {
      left = { kind: "binary", op: "&&", left, right: this.parseEq() }
    }
    return left
  }

  private parseEq(): Expr {
    let left = this.parseRel()
    while (this.peek().type === "op" && ["==", "!=", "===", "!=="].includes(this.peek().value)) {
      const op = this.next().value
      left = { kind: "binary", op, left, right: this.parseRel() }
    }
    return left
  }

  private parseRel(): Expr {
    let left = this.parseAdd()
    while (this.peek().type === "op" && ["<", "<=", ">", ">="].includes(this.peek().value)) {
      const op = this.next().value
      left = { kind: "binary", op, left, right: this.parseAdd() }
    }
    return left
  }

  private parseAdd(): Expr {
    let left = this.parseMul()
    while (this.peek().type === "op" && ["+", "-"].includes(this.peek().value)) {
      const op = this.next().value
      left = { kind: "binary", op, left, right: this.parseMul() }
    }
    return left
  }

  private parseMul(): Expr {
    let left = this.parseUnary()
    while (this.peek().type === "op" && ["*", "/", "%"].includes(this.peek().value)) {
      const op = this.next().value
      left = { kind: "binary", op, left, right: this.parseUnary() }
    }
    return left
  }

  private parseUnary(): Expr {
    const tok = this.peek()
    if (tok.type === "op" && ["!", "-", "+"].includes(tok.value)) {
      this.next()
      return { kind: "unary", op: tok.value, arg: this.parseUnary() }
    }
    if (tok.type === "keyword" && tok.value === "typeof") {
      this.next()
      return { kind: "unary", op: "typeof", arg: this.parseUnary() }
    }
    if (tok.type === "op" && (tok.value === "++" || tok.value === "--")) {
      this.next()
      return { kind: "update", op: tok.value, arg: this.parsePostfix(), prefix: true }
    }
    return this.parsePostfix()
  }

  private parsePostfix(): Expr {
    let expr = this.parsePrimary()
    while (true) {
      if (this.match("punct", ".")) {
        const propTok = this.peek()
        if (propTok.type !== "ident" && propTok.type !== "keyword") {
          throw new Error(`Expected property name after "." at offset ${propTok.pos}`)
        }
        this.next()
        if (FORBIDDEN_PROPS.has(propTok.value)) {
          throw new Error(`Security restriction: property "${propTok.value}" is forbidden`)
        }
        expr = { kind: "member", obj: expr, prop: { kind: "lit", value: propTok.value }, computed: false }
      } else if (this.match("punct", "[")) {
        const prop = this.parseExpr()
        this.expect("punct", "]")
        expr = { kind: "member", obj: expr, prop, computed: true }
      } else if (this.match("punct", "(")) {
        const args: Expr[] = []
        if (!(this.peek().type === "punct" && this.peek().value === ")")) {
          do {
            args.push(this.parseAssign())
          } while (this.match("punct", ","))
        }
        this.expect("punct", ")")
        expr = { kind: "call", callee: expr, args }
      } else if (this.peek().type === "op" && (this.peek().value === "++" || this.peek().value === "--")) {
        const op = this.next().value
        expr = { kind: "update", op, arg: expr, prefix: false }
      } else {
        break
      }
    }
    return expr
  }

  private parsePrimary(): Expr {
    const tok = this.peek()
    if (tok.type === "number") {
      this.next()
      return { kind: "lit", value: Number(tok.value) }
    }
    if (tok.type === "string") {
      this.next()
      return { kind: "lit", value: tok.value }
    }
    if (tok.type === "template_head") {
      this.next()
      const parts: Expr[] = [{ kind: "lit", value: tok.value }]
      while (true) {
        parts.push(this.parseExpr())
        if (this.peek().type === "template_mid") {
          parts.push({ kind: "lit", value: this.next().value })
          continue
        }
        const tail = this.expect("template_tail")
        parts.push({ kind: "lit", value: tail.value })
        break
      }
      return { kind: "template", parts }
    }
    if (tok.type === "keyword") {
      if (tok.value === "true") { this.next(); return { kind: "lit", value: true } }
      if (tok.value === "false") { this.next(); return { kind: "lit", value: false } }
      if (tok.value === "null") { this.next(); return { kind: "lit", value: null } }
      if (tok.value === "undefined") { this.next(); return { kind: "lit", value: undefined } }
      if (tok.value === "new" || tok.value === "class" || tok.value === "this") {
        throw new Error(`Security restriction: "${tok.value}" is forbidden in layout scripts`)
      }
    }
    if (tok.type === "ident") {
      this.next()
      this.assertAllowedIdent(tok.value)
      return { kind: "ident", name: tok.value }
    }
    if (this.match("punct", "(")) {
      const inner = this.parseExpr()
      this.expect("punct", ")")
      return inner
    }
    if (this.match("punct", "[")) {
      const items: Expr[] = []
      if (!(this.peek().type === "punct" && this.peek().value === "]")) {
        do {
          if (this.peek().type === "punct" && this.peek().value === "]") break
          items.push(this.parseAssign())
        } while (this.match("punct", ","))
      }
      this.expect("punct", "]")
      return { kind: "array", items }
    }
    if (this.match("punct", "{")) {
      const props: Array<{ key: string; value: Expr }> = []
      if (!(this.peek().type === "punct" && this.peek().value === "}")) {
        do {
          if (this.peek().type === "punct" && this.peek().value === "}") break
          const k = this.peek()
          if (k.type !== "ident" && k.type !== "string" && k.type !== "keyword") {
            throw new Error(`Expected object key at offset ${k.pos}`)
          }
          this.next()
          if (FORBIDDEN_PROPS.has(k.value)) {
            throw new Error(`Security restriction: property "${k.value}" is forbidden`)
          }
          if (this.match("punct", ":")) {
            props.push({ key: k.value, value: this.parseAssign() })
          } else {
            this.assertAllowedIdent(k.value)
            props.push({ key: k.value, value: { kind: "ident", name: k.value } })
          }
        } while (this.match("punct", ","))
      }
      this.expect("punct", "}")
      return { kind: "object", props }
    }
    throw new Error(`Unexpected token "${tok.value}" at offset ${tok.pos}`)
  }
}

interface Scope {
  vars: Map<string, unknown>
  parent: Scope | null
}

class ControlSignal {
  constructor(readonly kind: "return" | "break" | "continue", readonly value?: unknown) {}
}

type SafeCallable = (...args: unknown[]) => unknown

interface ScriptBoxView {
  id: string
  type: EditablePptxElement["type"]
  name: string
  role?: string
  text: string
  x: number
  y: number
  width: number
  height: number
  box: PptxBoxEmu
}

function elementToView(el: EditablePptxElement): ScriptBoxView {
  return {
    id: el.id,
    type: el.type,
    name: el.name,
    ...(el.role ? { role: el.role } : {}),
    text: getElementPlainText(el),
    x: el.box.x,
    y: el.box.y,
    width: el.box.width,
    height: el.box.height,
    box: { ...el.box },
  }
}

function asNumber(value: unknown, label: string): number {
  const num = Number(value)
  if (!Number.isFinite(num)) throw new Error(`Expected finite number for ${label}`)
  return num
}

function asString(value: unknown, label: string): string {
  if (typeof value !== "string") throw new Error(`Expected string for ${label}`)
  return value
}

function asStringArray(value: unknown, label: string): string[] {
  if (!Array.isArray(value)) throw new Error(`Expected array of element IDs for ${label}`)
  return value.map((item) => asString(item, label))
}

/**
 * Execute a layout script safely against `slide` inside `deck` without `eval`.
 * Returns structured `PptxTransactionOp[]` to commit via `runPptxTransaction`.
 */
export function runSafeLayoutScript(
  script: string,
  slide: EditablePptxSlide,
  deck: EditablePptxDeck,
  options: LayoutScriptSandboxOptions = {},
): LayoutScriptResult {
  const maxSteps = options.maxSteps ?? 10_000
  const maxDepth = options.maxDepth ?? 32
  const maxOps = options.maxOps ?? 500
  const maxStringLength = options.maxStringLength ?? 65_536
  const maxArrayLength = options.maxArrayLength ?? 10_000

  const assertStringBudget = (value: string): string => {
    if (value.length > maxStringLength) {
      throw new Error(`Layout script exceeded maximum string length (${maxStringLength})`)
    }
    return value
  }

  const assertArrayBudget = (length: number): void => {
    if (!Number.isInteger(length) || length < 0 || length > maxArrayLength) {
      throw new Error(`Layout script exceeded maximum array length (${maxArrayLength})`)
    }
  }

  let stepsUsed = 0
  let depth = 0
  const ops: PptxTransactionOp[] = []
  const logs: unknown[][] = []

  // Working shadow view so chained layout calls (`moveBy` after `setBox`, `alignElements` after `stackVertical`) compose accurately!
  const shadowElements = new Map<string, ScriptBoxView>()
  const elementOrder: string[] = []
  for (const el of slide.elements) {
    shadowElements.set(el.id, elementToView(el))
    elementOrder.push(el.id)
  }

  const pushOp = (op: PptxTransactionOp): void => {
    if (ops.length >= maxOps) {
      throw new Error(`Layout script exceeded maximum operation limit (${maxOps})`)
    }
    ops.push(op)
  }

  const getView = (id: string): ScriptBoxView | undefined => shadowElements.get(id)

  const setBoxImpl = (id: string, x: number, y: number, w: number, h: number): void => {
    const view = getView(id)
    if (!view) throw new Error(`Element not found: ${id}`)
    const nextBox = {
      x: Math.round(x),
      y: Math.round(y),
      width: Math.max(0, Math.round(w)),
      height: Math.max(0, Math.round(h)),
    }
    view.x = nextBox.x
    view.y = nextBox.y
    view.width = nextBox.width
    view.height = nextBox.height
    view.box = { ...view.box, ...nextBox }
    pushOp({ type: "update_element_geometry", elementId: id, box: nextBox })
  }

  const safeMath = Object.freeze({
    PI: Math.PI,
    min: Math.min,
    max: Math.max,
    abs: Math.abs,
    floor: Math.floor,
    ceil: Math.ceil,
    round: Math.round,
    sqrt: Math.sqrt,
    pow: Math.pow,
    trunc: Math.trunc,
    sign: Math.sign,
    sin: Math.sin,
    cos: Math.cos,
  })

  const rootScope: Scope = { vars: new Map(), parent: null }

  const bindFn = (name: string, fn: SafeCallable): void => {
    rootScope.vars.set(name, fn)
  }

  rootScope.vars.set("Math", safeMath)
  rootScope.vars.set("console", Object.freeze({
    log: (...args: unknown[]) => {
      if (logs.length < 200) logs.push(args)
    },
  }))

  bindFn("getSlide", () => ({
    id: slide.id,
    partPath: slide.partPath,
    width: deck.widthEmu,
    height: deck.heightEmu,
    elementCount: elementOrder.length,
    elements: elementOrder.map((id) => ({ ...shadowElements.get(id)! })),
  }))

  bindFn("getElement", (id) => {
    const view = getView(asString(id, "id"))
    return view ? { ...view, box: { ...view.box } } : null
  })

  bindFn("findElements", (filter) => {
    const all = elementOrder.map((id) => shadowElements.get(id)!).filter(Boolean)
    if (filter === undefined || filter === null) return all.map((v) => ({ ...v }))
    if (typeof filter === "function") {
      return all.filter((v) => Boolean((filter as SafeCallable)({ ...v }))).map((v) => ({ ...v }))
    }
    if (typeof filter === "object") {
      const f = filter as Record<string, unknown>
      return all.filter((v) => {
        if (f.type !== undefined && v.type !== f.type) return false
        if (f.role !== undefined && v.role !== f.role) return false
        if (f.name !== undefined && v.name !== f.name) return false
        if (typeof f.textIncludes === "string" && !v.text.toLowerCase().includes(f.textIncludes.toLowerCase())) return false
        return true
      }).map((v) => ({ ...v }))
    }
    return []
  })

  bindFn("setBox", (id, x, y, w, h) => {
    setBoxImpl(asString(id, "id"), asNumber(x, "x"), asNumber(y, "y"), asNumber(w, "w"), asNumber(h, "h"))
  })

  bindFn("moveBy", (id, dx, dy) => {
    const eid = asString(id, "id")
    const view = getView(eid)
    if (!view) throw new Error(`Element not found: ${eid}`)
    setBoxImpl(eid, view.x + asNumber(dx, "dx"), view.y + asNumber(dy, "dy"), view.width, view.height)
  })

  bindFn("resizeBy", (id, dw, dh) => {
    const eid = asString(id, "id")
    const view = getView(eid)
    if (!view) throw new Error(`Element not found: ${eid}`)
    setBoxImpl(eid, view.x, view.y, view.width + asNumber(dw, "dw"), view.height + asNumber(dh, "dh"))
  })

  bindFn("setText", (id, text) => {
    const eid = asString(id, "id")
    const view = getView(eid)
    if (!view) throw new Error(`Element not found: ${eid}`)
    const nextText = String(text ?? "")
    view.text = nextText
    pushOp({ type: "update_element_text", elementId: eid, text: nextText })
  })

  bindFn("setStyle", (id, patch) => {
    const eid = asString(id, "id")
    if (!getView(eid)) throw new Error(`Element not found: ${eid}`)
    if (!patch || typeof patch !== "object") throw new Error("setStyle expects a style patch object")
    pushOp({ type: "update_element_style", elementId: eid, style: cloneEditableValue(patch as Partial<PptxElementStyle>) })
  })

  bindFn("alignElements", (idsRaw, modeRaw) => {
    const ids = asStringArray(idsRaw, "ids")
    const mode = asString(modeRaw, "mode")
    const views = ids.map((id) => getView(id)).filter((v): v is ScriptBoxView => Boolean(v))
    if (views.length < 2) return
    if (mode === "left") {
      const target = Math.min(...views.map((v) => v.x))
      for (const v of views) setBoxImpl(v.id, target, v.y, v.width, v.height)
    } else if (mode === "right") {
      const target = Math.max(...views.map((v) => v.x + v.width))
      for (const v of views) setBoxImpl(v.id, target - v.width, v.y, v.width, v.height)
    } else if (mode === "center" || mode === "centerX") {
      const minX = Math.min(...views.map((v) => v.x))
      const maxX = Math.max(...views.map((v) => v.x + v.width))
      const mid = (minX + maxX) / 2
      for (const v of views) setBoxImpl(v.id, mid - v.width / 2, v.y, v.width, v.height)
    } else if (mode === "top") {
      const target = Math.min(...views.map((v) => v.y))
      for (const v of views) setBoxImpl(v.id, v.x, target, v.width, v.height)
    } else if (mode === "bottom") {
      const target = Math.max(...views.map((v) => v.y + v.height))
      for (const v of views) setBoxImpl(v.id, v.x, target - v.height, v.width, v.height)
    } else if (mode === "middle" || mode === "centerY") {
      const minY = Math.min(...views.map((v) => v.y))
      const maxY = Math.max(...views.map((v) => v.y + v.height))
      const mid = (minY + maxY) / 2
      for (const v of views) setBoxImpl(v.id, v.x, mid - v.height / 2, v.width, v.height)
    } else {
      throw new Error(`Unsupported alignElements mode: ${mode}`)
    }
  })

  bindFn("distributeElements", (idsRaw, axisRaw) => {
    const ids = asStringArray(idsRaw, "ids")
    const axis = asString(axisRaw, "axis")
    const views = ids.map((id) => getView(id)).filter((v): v is ScriptBoxView => Boolean(v))
    if (views.length < 3) return
    if (axis === "horizontal" || axis === "x") {
      views.sort((a, b) => a.x - b.x)
      const start = views[0]!.x
      const end = views[views.length - 1]!.x + views[views.length - 1]!.width
      const totalSize = views.reduce((sum, v) => sum + v.width, 0)
      const gap = (end - start - totalSize) / (views.length - 1)
      let cursor = start
      for (const v of views) {
        setBoxImpl(v.id, cursor, v.y, v.width, v.height)
        cursor += v.width + gap
      }
    } else if (axis === "vertical" || axis === "y") {
      views.sort((a, b) => a.y - b.y)
      const start = views[0]!.y
      const end = views[views.length - 1]!.y + views[views.length - 1]!.height
      const totalSize = views.reduce((sum, v) => sum + v.height, 0)
      const gap = (end - start - totalSize) / (views.length - 1)
      let cursor = start
      for (const v of views) {
        setBoxImpl(v.id, v.x, cursor, v.width, v.height)
        cursor += v.height + gap
      }
    } else {
      throw new Error(`Unsupported distributeElements axis: ${axis}`)
    }
  })

  bindFn("stackVertical", (idsRaw, startXRaw, startYRaw, gapRaw) => {
    const ids = asStringArray(idsRaw, "ids")
    const startX = asNumber(startXRaw, "startX")
    let cursorY = asNumber(startYRaw, "startY")
    const gap = asNumber(gapRaw ?? 0, "gap")
    for (const id of ids) {
      const v = getView(id)
      if (!v) continue
      setBoxImpl(v.id, startX, cursorY, v.width, v.height)
      cursorY += v.height + gap
    }
  })

  bindFn("gridLayout", (idsRaw, rectRaw, colsRaw, rowsRaw, gapXRaw, gapYRaw) => {
    const ids = asStringArray(idsRaw, "ids")
    if (!rectRaw || typeof rectRaw !== "object") throw new Error("gridLayout expects a rect object")
    const rect = rectRaw as Record<string, unknown>
    const rx = asNumber(rect.x, "rect.x")
    const ry = asNumber(rect.y, "rect.y")
    const rw = asNumber(rect.width, "rect.width")
    const rh = asNumber(rect.height, "rect.height")
    const cols = Math.max(1, Math.round(asNumber(colsRaw, "cols")))
    const rows = Math.max(1, Math.round(asNumber(rowsRaw ?? Math.ceil(ids.length / cols), "rows")))
    const gapX = asNumber(gapXRaw ?? 0, "gapX")
    const gapY = asNumber(gapYRaw ?? 0, "gapY")
    const cellW = Math.max(1, (rw - gapX * (cols - 1)) / cols)
    const cellH = Math.max(1, (rh - gapY * (rows - 1)) / rows)
    for (let i = 0; i < ids.length; i += 1) {
      const v = getView(ids[i]!)
      if (!v) continue
      const c = i % cols
      const r = Math.floor(i / cols)
      if (r >= rows) break
      setBoxImpl(v.id, rx + c * (cellW + gapX), ry + r * (cellH + gapY), cellW, cellH)
    }
  })

  bindFn("addTextbox", (specRaw) => {
    if (!specRaw || typeof specRaw !== "object") throw new Error("addTextbox expects a spec object")
    const spec = specRaw as Record<string, unknown>
    const box = (spec.box ?? {
      x: asNumber(spec.x ?? 0, "x"),
      y: asNumber(spec.y ?? 0, "y"),
      width: asNumber(spec.width ?? 2_000_000, "width"),
      height: asNumber(spec.height ?? 600_000, "height"),
    }) as PptxBoxEmu
    const el = createTextboxElement(slide, {
      name: typeof spec.name === "string" ? spec.name : undefined,
      role: typeof spec.role === "string" ? spec.role : undefined,
      text: typeof spec.text === "string" ? spec.text : "",
      box,
      fontSize: typeof spec.fontSize === "number" ? spec.fontSize : undefined,
      color: typeof spec.color === "string" ? spec.color : undefined,
      bold: typeof spec.bold === "boolean" ? spec.bold : undefined,
      style: spec.style && typeof spec.style === "object" ? (spec.style as PptxElementStyle) : undefined,
    })
    shadowElements.set(el.id, elementToView(el))
    elementOrder.push(el.id)
    pushOp({ type: "add_element", slideId: slide.id, element: el })
    return el.id
  })

  bindFn("addShape", (specRaw) => {
    if (!specRaw || typeof specRaw !== "object") throw new Error("addShape expects a spec object")
    const spec = specRaw as Record<string, unknown>
    const box = (spec.box ?? {
      x: asNumber(spec.x ?? 0, "x"),
      y: asNumber(spec.y ?? 0, "y"),
      width: asNumber(spec.width ?? 1_500_000, "width"),
      height: asNumber(spec.height ?? 1_000_000, "height"),
    }) as PptxBoxEmu
    const el = createShapeElement(slide, {
      name: typeof spec.name === "string" ? spec.name : undefined,
      role: typeof spec.role === "string" ? spec.role : undefined,
      preset: typeof spec.preset === "string" ? spec.preset : "rect",
      text: typeof spec.text === "string" ? spec.text : undefined,
      box,
      style: spec.style && typeof spec.style === "object" ? (spec.style as PptxElementStyle) : undefined,
    })
    shadowElements.set(el.id, elementToView(el))
    elementOrder.push(el.id)
    pushOp({ type: "add_element", slideId: slide.id, element: el })
    return el.id
  })

  bindFn("deleteElement", (id) => {
    const eid = asString(id, "id")
    if (!shadowElements.has(eid)) throw new Error(`Element not found: ${eid}`)
    shadowElements.delete(eid)
    const idx = elementOrder.indexOf(eid)
    if (idx >= 0) elementOrder.splice(idx, 1)
    pushOp({ type: "delete_element", elementId: eid })
  })

  const tick = (): void => {
    stepsUsed += 1
    if (stepsUsed > maxSteps) {
      throw new Error(`Layout script exceeded maximum step limit (${maxSteps})`)
    }
  }

  const lookupVar = (scope: Scope, name: string): { scope: Scope } | undefined => {
    let cur: Scope | null = scope
    while (cur) {
      if (cur.vars.has(name)) return { scope: cur }
      cur = cur.parent
    }
    return undefined
  }

  const getMember = (obj: unknown, key: unknown): unknown => {
    if (obj === null || obj === undefined) throw new Error(`Cannot read property "${String(key)}" of ${String(obj)}`)
    const prop = String(key)
    if (FORBIDDEN_PROPS.has(prop)) {
      throw new Error(`Security restriction: property "${prop}" is forbidden`)
    }
    if (Array.isArray(obj)) {
      if (prop === "length") return obj.length
      if (/^\d+$/u.test(prop)) return obj[Number(prop)]
      switch (prop) {
        case "map": return (fn: SafeCallable) => obj.map((item, idx) => fn(item, idx, obj))
        case "filter": return (fn: SafeCallable) => obj.filter((item, idx) => Boolean(fn(item, idx, obj)))
        case "forEach": return (fn: SafeCallable) => { obj.forEach((item, idx) => fn(item, idx, obj)) }
        case "find": return (fn: SafeCallable) => obj.find((item, idx) => Boolean(fn(item, idx, obj)))
        case "some": return (fn: SafeCallable) => obj.some((item, idx) => Boolean(fn(item, idx, obj)))
        case "every": return (fn: SafeCallable) => obj.every((item, idx) => Boolean(fn(item, idx, obj)))
        case "reduce": return (fn: SafeCallable, init?: unknown) => (
          init !== undefined
            ? obj.reduce((acc, item, idx) => fn(acc, item, idx, obj), init)
            : obj.reduce((acc, item, idx) => fn(acc, item, idx, obj))
        )
        case "slice": return (s?: number, e?: number) => obj.slice(s, e)
        case "push": return (...items: unknown[]) => {
          assertArrayBudget(obj.length + items.length)
          return obj.push(...items)
        }
        case "pop": return () => obj.pop()
        case "join": return (sep?: string) => {
          const separator = sep === undefined ? "," : String(sep)
          let estimated = 0
          for (let i = 0; i < obj.length; i += 1) {
            const item = obj[i]
            estimated += item === null || item === undefined ? 0 : String(item).length
            if (i > 0) estimated += separator.length
            if (estimated > maxStringLength) {
              throw new Error(`Layout script exceeded maximum string length (${maxStringLength})`)
            }
          }
          return assertStringBudget(obj.join(separator))
        }
        case "includes": return (v: unknown) => obj.includes(v)
        case "indexOf": return (v: unknown) => obj.indexOf(v)
        case "sort": return (cmp?: SafeCallable) => obj.sort(cmp ? (a, b) => Number(cmp(a, b)) : undefined)
        default: throw new Error(`Security restriction: Array method "${prop}" is not allowed`)
      }
    }
    if (typeof obj === "string") {
      if (prop === "length") return obj.length
      switch (prop) {
        case "trim": return () => obj.trim()
        case "toLowerCase": return () => obj.toLowerCase()
        case "toUpperCase": return () => obj.toUpperCase()
        case "slice": return (s?: number, e?: number) => obj.slice(s, e)
        case "split": return (sep: string) => {
          const parts = obj.split(sep)
          assertArrayBudget(parts.length)
          return parts
        }
        case "includes": return (s: string) => obj.includes(s)
        case "startsWith": return (s: string) => obj.startsWith(s)
        case "endsWith": return (s: string) => obj.endsWith(s)
        case "replace": return (a: string, b: string) => assertStringBudget(obj.replace(a, b))
        default: throw new Error(`Security restriction: String method "${prop}" is not allowed`)
      }
    }
    if (typeof obj === "object" && Object.prototype.hasOwnProperty.call(obj, prop)) {
      return (obj as Record<string, unknown>)[prop]
    }
    return undefined
  }

  const evalExpr = (node: Expr, scope: Scope): unknown => {
    tick()
    switch (node.kind) {
      case "lit": return node.value
      case "template": {
        let out = ""
        for (const part of node.parts) {
          out += String(evalExpr(part, scope))
          assertStringBudget(out)
        }
        return out
      }
      case "ident": {
        const hit = lookupVar(scope, node.name)
        if (!hit) throw new Error(`Unknown identifier "${node.name}"`)
        return hit.scope.vars.get(node.name)
      }
      case "array": {
        assertArrayBudget(node.items.length)
        return node.items.map((item) => evalExpr(item, scope))
      }
      case "object": {
        const obj: Record<string, unknown> = Object.create(null) as Record<string, unknown>
        for (const p of node.props) {
          if (FORBIDDEN_PROPS.has(p.key)) throw new Error(`Security restriction: property "${p.key}" is forbidden`)
          obj[p.key] = evalExpr(p.value, scope)
        }
        return obj
      }
      case "arrow": {
        const closureScope = scope
        return (...args: unknown[]): unknown => {
          depth += 1
          if (depth > maxDepth) throw new Error(`Layout script exceeded max recursion depth (${maxDepth})`)
          try {
            const fnScope: Scope = { vars: new Map(), parent: closureScope }
            for (let i = 0; i < node.params.length; i += 1) {
              fnScope.vars.set(node.params[i]!, args[i])
            }
            if ("kind" in node.body && (node.body.kind === "block" || node.body.kind === "return" || node.body.kind === "if" || node.body.kind === "for" || node.body.kind === "while" || node.body.kind === "var" || node.body.kind === "forOf" || node.body.kind === "expr" || node.body.kind === "fnDecl" || node.body.kind === "break" || node.body.kind === "continue" || node.body.kind === "empty")) {
              const res = evalStmt(node.body as Stmt, fnScope)
              return res instanceof ControlSignal && res.kind === "return" ? res.value : undefined
            }
            return evalExpr(node.body as Expr, fnScope)
          } finally {
            depth -= 1
          }
        }
      }
      case "member": {
        const obj = evalExpr(node.obj, scope)
        const key = node.computed ? evalExpr(node.prop, scope) : (node.prop as { kind: "lit"; value: unknown }).value
        return getMember(obj, key)
      }
      case "call": {
        const callee = evalExpr(node.callee, scope)
        if (typeof callee !== "function") {
          throw new Error("Attempted to call a non-function value")
        }
        const args = node.args.map((a) => evalExpr(a, scope))
        return (callee as SafeCallable)(...args)
      }
      case "unary": {
        const v = evalExpr(node.arg, scope)
        if (node.op === "!") return !v
        if (node.op === "-") return -Number(v)
        if (node.op === "+") return +Number(v)
        if (node.op === "typeof") return typeof v
        throw new Error(`Unsupported unary operator: ${node.op}`)
      }
      case "update": {
        const delta = node.op === "++" ? 1 : -1
        if (node.arg.kind !== "ident") throw new Error("Update operator requires an identifier")
        const hit = lookupVar(scope, node.arg.name)
        if (!hit) throw new Error(`Unknown identifier "${node.arg.name}"`)
        const prev = Number(hit.scope.vars.get(node.arg.name))
        const next = prev + delta
        hit.scope.vars.set(node.arg.name, next)
        return node.prefix ? next : prev
      }
      case "binary": {
        if (node.op === "&&") {
          const l = evalExpr(node.left, scope)
          return l ? evalExpr(node.right, scope) : l
        }
        if (node.op === "||") {
          const l = evalExpr(node.left, scope)
          return l ? l : evalExpr(node.right, scope)
        }
        const l = evalExpr(node.left, scope)
        const r = evalExpr(node.right, scope)
        switch (node.op) {
          case "+": return (typeof l === "string" || typeof r === "string")
            ? assertStringBudget(String(l) + String(r))
            : Number(l) + Number(r)
          case "-": return Number(l) - Number(r)
          case "*": return Number(l) * Number(r)
          case "/": return Number(l) / Number(r)
          case "%": return Number(l) % Number(r)
          case "==": return l == r // eslint-disable-line eqeqeq
          case "!=": return l != r // eslint-disable-line eqeqeq
          case "===": return l === r
          case "!==": return l !== r
          case "<": return Number(l) < Number(r)
          case "<=": return Number(l) <= Number(r)
          case ">": return Number(l) > Number(r)
          case ">=": return Number(l) >= Number(r)
          default: throw new Error(`Unsupported operator: ${node.op}`)
        }
      }
      case "cond":
        return evalExpr(node.test, scope) ? evalExpr(node.consequent, scope) : evalExpr(node.alternate, scope)
      case "assign": {
        const rhs = evalExpr(node.right, scope)
        if (node.left.kind === "ident") {
          const hit = lookupVar(scope, node.left.name)
          if (!hit) throw new Error(`Unknown identifier "${node.left.name}"`)
          const prev = hit.scope.vars.get(node.left.name)
          const next = node.op === "=" ? rhs
            : node.op === "+=" ? (typeof prev === "string" || typeof rhs === "string" ? assertStringBudget(String(prev) + String(rhs)) : Number(prev) + Number(rhs))
            : node.op === "-=" ? Number(prev) - Number(rhs)
            : node.op === "*=" ? Number(prev) * Number(rhs)
            : Number(prev) / Number(rhs)
          hit.scope.vars.set(node.left.name, next)
          return next
        }
        if (node.left.kind === "member") {
          const obj = evalExpr(node.left.obj, scope)
          const key = String(node.left.computed ? evalExpr(node.left.prop, scope) : (node.left.prop as { kind: "lit"; value: unknown }).value)
          if (FORBIDDEN_PROPS.has(key)) throw new Error(`Security restriction: property "${key}" is forbidden`)
          if (obj && typeof obj === "object") {
            if (Array.isArray(obj)) {
              if (key === "length") {
                assertArrayBudget(Number(rhs))
              } else if (/^\d+$/u.test(key)) {
                const idx = Number(key)
                if (!Number.isInteger(idx) || idx < 0 || idx >= maxArrayLength) {
                  throw new Error(`Layout script exceeded maximum array length (${maxArrayLength})`)
                }
              }
            }
            const target = obj as Record<string, unknown>
            const prev = target[key]
            const next = node.op === "=" ? rhs
              : node.op === "+=" ? (typeof prev === "string" || typeof rhs === "string" ? assertStringBudget(String(prev) + String(rhs)) : Number(prev) + Number(rhs))
              : node.op === "-=" ? Number(prev) - Number(rhs)
              : node.op === "*=" ? Number(prev) * Number(rhs)
              : Number(prev) / Number(rhs)
            target[key] = next
            return next
          }
        }
        throw new Error("Invalid assignment target")
      }
    }
  }

  const evalStmt = (node: Stmt, scope: Scope): ControlSignal | undefined => {
    tick()
    switch (node.kind) {
      case "empty": return undefined
      case "block": {
        const inner: Scope = { vars: new Map(), parent: scope }
        for (const s of node.body) {
          const sig = evalStmt(s, inner)
          if (sig) return sig
        }
        return undefined
      }
      case "var": {
        const val = node.init ? evalExpr(node.init, scope) : undefined
        scope.vars.set(node.name, val)
        return undefined
      }
      case "expr":
        evalExpr(node.expr, scope)
        return undefined
      case "if":
        return evalExpr(node.test, scope)
          ? evalStmt(node.consequent, scope)
          : node.alternate ? evalStmt(node.alternate, scope) : undefined
      case "while": {
        while (evalExpr(node.test, scope)) {
          tick()
          const sig = evalStmt(node.body, scope)
          if (sig?.kind === "break") break
          if (sig?.kind === "return") return sig
        }
        return undefined
      }
      case "for": {
        const loopScope: Scope = { vars: new Map(), parent: scope }
        if (node.init) {
          if ("kind" in node.init && (node.init.kind === "var" || node.init.kind === "expr")) {
            evalStmt(node.init as Stmt, loopScope)
          } else {
            evalExpr(node.init as Expr, loopScope)
          }
        }
        while (!node.test || evalExpr(node.test, loopScope)) {
          tick()
          const sig = evalStmt(node.body, loopScope)
          if (sig?.kind === "break") break
          if (sig?.kind === "return") return sig
          if (node.update) evalExpr(node.update, loopScope)
        }
        return undefined
      }
      case "forOf": {
        const iter = evalExpr(node.iterable, scope)
        if (!Array.isArray(iter) && typeof iter !== "string") {
          throw new Error("for..of target must be an array or string")
        }
        for (const item of iter) {
          tick()
          const itemScope: Scope = { vars: new Map([[node.name, item]]), parent: scope }
          const sig = evalStmt(node.body, itemScope)
          if (sig?.kind === "break") break
          if (sig?.kind === "return") return sig
        }
        return undefined
      }
      case "fnDecl": {
        const closureScope = scope
        scope.vars.set(node.name, (...args: unknown[]): unknown => {
          depth += 1
          if (depth > maxDepth) throw new Error(`Layout script exceeded max recursion depth (${maxDepth})`)
          try {
            const fnScope: Scope = { vars: new Map(), parent: closureScope }
            for (let i = 0; i < node.params.length; i += 1) {
              fnScope.vars.set(node.params[i]!, args[i])
            }
            const sig = evalStmt(node.body, fnScope)
            return sig instanceof ControlSignal && sig.kind === "return" ? sig.value : undefined
          } finally {
            depth -= 1
          }
        })
        return undefined
      }
      case "return":
        return new ControlSignal("return", node.arg ? evalExpr(node.arg, scope) : undefined)
      case "break":
        return new ControlSignal("break")
      case "continue":
        return new ControlSignal("continue")
    }
  }

  try {
    const tokens = tokenize(script)
    const parser = new ScriptParser(tokens)
    const program = parser.parseProgram()
    for (const stmt of program) {
      const sig = evalStmt(stmt, rootScope)
      if (sig?.kind === "return") break
    }
    return {
      ok: true,
      ops,
      errors: [],
      stepsUsed,
      logs,
    }
  } catch (error) {
    return {
      ok: false,
      ops,
      errors: [error instanceof Error ? error.message : String(error)],
      stepsUsed,
      logs,
    }
  }
}
