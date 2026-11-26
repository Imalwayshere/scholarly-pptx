import { spawn } from 'node:child_process'
import { fileURLToPath } from 'node:url'

const runtimeFile = (path) => fileURLToPath(new URL(`../runtime/${path}`, import.meta.url))
const child = spawn(process.execPath, [
  runtimeFile('node_modules/tsx/dist/cli.mjs'),
  runtimeFile('src/cli.ts'),
  ...process.argv.slice(2),
], { stdio: 'inherit', windowsHide: true })

child.on('error', (error) => {
  console.error(error.message)
  process.exitCode = 1
})
child.on('exit', (code) => { process.exitCode = code ?? 1 })
