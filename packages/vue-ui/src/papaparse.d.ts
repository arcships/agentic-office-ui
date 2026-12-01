declare module "papaparse" {
  export interface ParseError {
    type?: string
    code?: string
    message?: string
    row?: number
  }
  export interface ParseResult<T> {
    data: T[]
    errors: ParseError[]
    meta: {
      delimiter: string
      linebreak: string
      aborted: boolean
      truncated: boolean
      fields?: string[]
    }
  }
  const Papa: {
    parse<T>(text: string, config?: Record<string, unknown>): ParseResult<T>
  }
  export default Papa
}
