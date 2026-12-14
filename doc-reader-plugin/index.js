import { spawn } from 'node:child_process'
import { existsSync } from 'node:fs'
import { homedir } from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const SCRIPT = path.join(path.dirname(fileURLToPath(import.meta.url)), 'read_doc.py')

export const inject = ['tools', 'workingDirectory']

const PARAMETERS = {
  type: 'object',
  properties: {
    path: {
      type: 'string',
      description: '文档路径：绝对路径，或相对当前会话工作目录的路径。',
    },
    images: {
      type: 'string',
      description: '可选。把内嵌图片（或扫描 PDF 的页面图）导出到该目录（相对当前工作目录），输出末尾列出图片路径，之后可用图片查看工具逐张读取。',
    },
    pages: {
      type: 'string',
      description: '可选。PDF 页范围，如 "3" 或 "2-5"。',
    },
    sheet: {
      type: 'string',
      description: '可选。xlsx 只读取该名称的工作表。',
    },
    max_rows: {
      type: 'integer',
      description: '可选。xlsx 每个工作表最多读取的行数，默认 200。',
    },
    max_chars: {
      type: 'integer',
      description: '可选。输出字符上限，默认 200000。',
    },
  },
  required: ['path'],
}

const DESCRIPTION = [
  '读取 Word(.docx/.dotx)、PowerPoint(.pptx/.potx)、PDF、Excel(.xlsx/.xlsm) 文档以及旧版 .doc/.ppt/.xls 的正文、标题、表格和内嵌图片，返回 Markdown。',
  '用于总结、问答或引用文档内容；不要用它创建或编辑文档。',
].join('')

/** Resolve the Python interpreter: explicit config, env, bundled runtime, then PATH. */
function resolvePython(config) {
  const explicit = [
    config?.pythonPath,
    process.env.DOC_READER_PYTHON,
    process.env.DSH_PYTHON,
  ].filter(p => typeof p === 'string' && p.length > 0)
  for (const p of explicit) {
    if (existsSync(p)) return p
  }
  const bundled = path.join(
    homedir(), '.dsh', 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python',
    process.platform === 'win32' ? 'python.exe' : 'bin/python3',
  )
  if (existsSync(bundled)) return bundled
  return process.platform === 'win32' ? 'python' : 'python3'
}

/** Run read_doc.py and collect stdout/stderr as UTF-8 text. */
function runScript(python, args, { cwd, signal, env }) {
  return new Promise((resolve, reject) => {
    let stdout = ''
    let stderr = ''
    const child = spawn(python, [SCRIPT, ...args], {
      cwd,
      env,
      windowsHide: true,
      signal,
    })
    child.stdout.setEncoding('utf8')
    child.stderr.setEncoding('utf8')
    child.stdout.on('data', chunk => { stdout += chunk })
    child.stderr.on('data', chunk => { stderr += chunk })
    child.on('error', reject)
    child.on('close', code => resolve({ code, stdout, stderr }))
  })
}

export function apply(ctx, config = {}) {
  const python = resolvePython(config)

  const env = { ...process.env }
  if (typeof config.popplerBin === 'string' && config.popplerBin.length > 0) {
    env.DOC_READER_POPPLER_BIN = config.popplerBin
  }
  if (typeof config.sofficePath === 'string' && config.sofficePath.length > 0) {
    env.DOC_READER_SOFFICE = config.sofficePath
  }

  ctx.tools.register({
    name: 'read_document',
    description: DESCRIPTION,
    parameters: PARAMETERS,
    output: {
      schema: {
        type: 'object',
        properties: { content: { type: 'string' } },
        required: ['content'],
        additionalProperties: false,
      },
      render: (_args, value) => [{ type: 'text', text: value.content }],
    },
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      const cwd = exec.agent
        ? ctx.workingDirectory.get(exec.agent.session)
        : ctx.workingDirectory.defaultDirectory
      const target = path.resolve(cwd, args.path)
      const cli = [target]
      if (typeof args.images === 'string' && args.images.length > 0) {
        cli.push('--images', path.resolve(cwd, args.images))
      }
      if (typeof args.pages === 'string' && args.pages.length > 0) {
        cli.push('--pages', args.pages)
      }
      if (typeof args.sheet === 'string' && args.sheet.length > 0) {
        cli.push('--sheet', args.sheet)
      }
      if (typeof args.max_rows === 'number') {
        cli.push('--max-rows', String(args.max_rows))
      }
      if (typeof args.max_chars === 'number') {
        cli.push('--max-chars', String(args.max_chars))
      }

      let result
      try {
        result = await runScript(python, cli, { cwd, signal: exec.signal, env })
      } catch (error) {
        if (error?.name === 'AbortError') throw error
        throw new Error(`无法启动 Python（${python}）：${error?.message ?? String(error)}`)
      }
      const text = result.stdout.trim()
      if (result.code !== 0) {
        const message = (result.stderr.trim() || text || `read_document 退出码 ${result.code}`)
        throw new Error(message)
      }
      return { content: text || '（文档为空或没有可提取的文字）' }
    },
  })
}
