/**
 * Paper digest — a bundled skill for DeepSeek Harness.
 *
 * Registers the `paper-digest` skill from the SKILL.md shipped inside this
 * package. The skill body stays a plain Markdown file so it can be edited and
 * diffed like any other document; this module only reads its frontmatter and
 * hands the content to the Host `skills` registry.
 */
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = path.dirname(fileURLToPath(import.meta.url))
const DEFAULT_SKILL_FILE = path.join(ROOT, 'skill', 'SKILL.md')

export const name = 'paper-digest'
export const inject = ['skills']

/**
 * Split a SKILL.md into its single-line `key: value` frontmatter and body.
 * Only the two fields the registry needs are read; unknown fields are kept
 * out of the contract so the file can carry human notes.
 */
function parseFrontmatter(text) {
  const match = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?/.exec(text)
  if (match === null) throw new Error('SKILL.md is missing its YAML frontmatter')
  const meta = {}
  for (const line of match[1].split(/\r?\n/)) {
    const pair = /^([A-Za-z][\w-]*):[ \t]*(.*)$/.exec(line)
    if (pair === null) continue
    const value = pair[2].trim().replace(/^['"]|['"]$/g, '')
    if (value !== '') meta[pair[1]] = value
  }
  return { meta, body: text.slice(match[0].length).trimStart() }
}

export function apply(ctx, config = {}) {
  const configured = typeof config.skillFile === 'string' && config.skillFile.trim() !== ''
    ? config.skillFile.trim()
    : undefined
  const skillFile = configured === undefined
    ? DEFAULT_SKILL_FILE
    : path.resolve(ROOT, configured)

  const { meta, body } = parseFrontmatter(readFileSync(skillFile, 'utf8'))
  if (meta.name === undefined || meta.description === undefined) {
    throw new Error(`paper-digest: ${skillFile} must declare name and description in its frontmatter`)
  }

  ctx.effect(() => ctx.skills.register({
    name: meta.name,
    description: meta.description,
    content: body,
    source: 'custom',
    provider: name,
    path: skillFile,
    resourceBase: { kind: 'directory', path: path.dirname(skillFile) },
  }))
}
