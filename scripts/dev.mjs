import { spawn } from 'node:child_process'
import { existsSync } from 'node:fs'

/**
 * Levanta la API y el frontend juntos con un solo `npm run dev`.
 * Se usa node directamente (no npm) para que funcione igual en Windows.
 */

const viteBin = 'node_modules/vite/bin/vite.js'

if (!existsSync(viteBin)) {
  console.error('No encuentro Vite. Corre primero: npm install')
  process.exit(1)
}

if (!existsSync('.env')) {
  console.error(
    'Falta el archivo .env con las credenciales de Azure.\n' +
      'Copia .env.example como .env y completa los valores.',
  )
  process.exit(1)
}

const processes = [
  spawn(process.execPath, ['--env-file=.env', 'server/index.mjs'], {
    stdio: 'inherit',
  }),
  spawn(process.execPath, [viteBin], { stdio: 'inherit' }),
]

/** Si uno se cae, se bajan los dos para no dejar procesos huérfanos */
function shutdown(code) {
  for (const child of processes) {
    if (!child.killed) child.kill()
  }

  process.exit(code ?? 0)
}

for (const child of processes) {
  child.on('exit', (code) => shutdown(code))
}

process.on('SIGINT', () => shutdown(0))
process.on('SIGTERM', () => shutdown(0))
