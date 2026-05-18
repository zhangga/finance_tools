import express from 'express'
import { existsSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const root = path.resolve(__dirname, '..')
const dist = path.join(root, 'dist')
const port = Number(process.env.PORT ?? 4174)

const app = express()

app.get('/api/health', (_request, response) => {
  response.json({ ok: true, service: 'finance-validator' })
})

if (existsSync(dist)) {
  app.use(express.static(dist))
  app.get('*splat', (_request, response) => {
    response.sendFile(path.join(dist, 'index.html'))
  })
} else {
  app.get('*splat', (_request, response) => {
    response.status(404).send('dist not found. Run npm run build first.')
  })
}

app.listen(port, () => {
  console.log(`Finance Validator listening on http://localhost:${port}`)
})
