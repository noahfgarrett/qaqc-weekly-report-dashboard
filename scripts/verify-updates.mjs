import assert from 'node:assert/strict'
import { build } from 'vite'

const bundle = await build({
  configFile: false,
  logLevel: 'silent',
  define: {
    __GITHUB_REPO__: JSON.stringify('example/dashboard'),
    __APP_VERSION__: JSON.stringify('1.3.9'),
  },
  build: { ssr: 'src/services/updateChecker.ts', target: 'esnext', write: false },
})
const source = bundle.output[0].code
const { checkForUpdate } = await import('data:text/javascript;base64,' + Buffer.from(source).toString('base64'))
globalThis.window = globalThis

const manifest = { version: '1.3.10', notes: ['New release'] }
const release = {
  tag_name: 'v1.3.10',
  assets: [{ name: 'dashboard.html', url: 'asset', browser_download_url: 'download' }],
}
const calls = []
function respondWith(...responses) {
  calls.length = 0
  globalThis.fetch = async (url, options) => {
    calls.push([options.method ?? 'GET', url])
    const next = responses.shift()
    if (next === undefined) throw new Error('Unexpected request')
    return typeof next === 'number' ? new Response(null, { status: next }) : Response.json(next)
  }
}

respondWith(manifest, 200)
const update = await checkForUpdate()
assert.equal(update.assetName, 'QAQC-Weekly-Report-Dashboard-v1.3.10.html')
assert.equal(update.releaseNotes, 'New release')
assert.equal(update.rawDownloadUrl, 'https://raw.githubusercontent.com/example/dashboard/v1.3.10/release/QAQC-Weekly-Report-Dashboard.html')
assert.deepEqual(calls[1], ['HEAD', update.rawDownloadUrl])
assert.equal(calls.length, 2)

respondWith({ version: '1.3.9' })
assert.equal(await checkForUpdate(), null)
assert.equal(calls.length, 1)

respondWith(404, release)
assert.equal((await checkForUpdate()).assetName, 'dashboard.html')
assert.equal(calls[1][1], 'https://api.github.com/repos/example/dashboard/releases/latest')

respondWith(manifest, 404, { tag_name: 'v1.3.9' })
assert.equal(await checkForUpdate(), null, 'Do not advertise an unpublished build')

respondWith(503, 403)
await assert.rejects(checkForUpdate(), /HTTP 403/)
respondWith({ version: 'invalid' }, { ...release, assets: [] })
await assert.rejects(checkForUpdate(), /No packaged HTML/)
console.log('Update discovery, fallback, unpublished tags and failed checks verified.')
