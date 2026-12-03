/**
 * Let Quire's sidebar editor open macro-enabled workbooks.
 *
 * Quire's Host half already resolves `.xlsm`, `.xltx` and `.xltm` to the xlsx
 * engine (`kindOf` in lib/render.js), but the Client half only advertises
 * docx/xlsx/pptx to the document-preview registry, so those suffixes never reach
 * it. This script widens that one registration: two arrays in the installed
 * package's lib/client.js.
 *
 * Why a script instead of hand editing: a Quire upgrade replaces the file, so
 * re-run this after one (`node tools/enable-quire-xlsm.mjs`). It is idempotent,
 * keeps a timestamped backup of the original next to it, and verifies the file
 * still parses before writing.
 *
 *   node tools/enable-quire-xlsm.mjs [--check] [--profile <name>]
 */
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'

const args = process.argv.slice(2)
const checkOnly = args.includes('--check')
const profileIndex = args.indexOf('--profile')
const profile = profileIndex >= 0 ? args[profileIndex + 1] : (process.env.DSH_PROFILE ?? 'desktop')

const target = path.join(os.homedir(), '.dsh', 'profiles', profile, 'node_modules', '@precinct', 'quire', 'lib', 'client.js')
if (!fs.existsSync(target)) {
  console.error(`找不到 Quire 的客户端文件：${target}`)
  process.exit(2)
}

const WANTED = ['docm', 'dotx', 'dotm', 'xlsm', 'xltx', 'xltm']
const before = fs.readFileSync(target, 'utf8')
const already = /extensions:\s*\[[^\]]*'xlsm'/.test(before)
if (already) {
  console.log('已经打过补丁（extensions 里已有 xlsm），无需再改。')
  process.exit(0)
}

const extensionPattern = /extensions:\s*\[([^\]]*)\]/
const binaryPattern = /binaryExtensions:\s*\[([^\]]*)\]/
const extensionMatch = extensionPattern.exec(before)
const binaryMatch = binaryPattern.exec(before)
if (extensionMatch === null || binaryMatch === null) {
  console.error('补丁位置找不到：Quire 的注册代码变了，请人工检查。')
  process.exit(3)
}

const widen = (list) => {
  const names = [...list.matchAll(/'([^']+)'/g)].map((match) => match[1])
  for (const suffix of WANTED) if (!names.includes(suffix)) names.push(suffix)
  return names.map((name) => `'${name}'`).join(', ')
}

const patched = before
  .replace(extensionPattern, `extensions: [${widen(extensionMatch[1])}]`)
  .replace(binaryPattern, `binaryExtensions: [${widen(binaryMatch[1])}]`)

if (checkOnly) {
  console.log('未打补丁；将把后缀表扩为：xlsm xltx xltm')
  process.exit(1)
}

// The bundle is a plain script loaded by the client module loader; a syntax
// error here would blank the editor, so check before writing.
try {
  new Function(patched)
} catch (error) {
  console.error(`改完的客户端代码有语法错误，已放弃写入：${error.message}`)
  process.exit(4)
}

const stamp = new Date()
const pad = (value) => String(value).padStart(2, '0')
const backup = `${target}.bak-xlsm-${stamp.getFullYear()}${pad(stamp.getMonth() + 1)}${pad(stamp.getDate())}-${pad(stamp.getHours())}${pad(stamp.getMinutes())}${pad(stamp.getSeconds())}`
fs.copyFileSync(target, backup)
fs.writeFileSync(target, patched, 'utf8')
console.log(`已打补丁：${target}`)
console.log(`原文件备份：${backup}`)
console.log('刷新页面后，.xlsm / .xltx / .xltm 会由 Quire 编辑器打开。')
