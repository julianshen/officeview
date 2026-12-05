/**
 * `import.meta.url`, declared here because the package's tsconfig has no DOM or Node types (so any other host API
 * fails typecheck). It exists in browsers, workers, Node and Bun alike.
 */
interface ImportMeta {
  readonly url: string
}
