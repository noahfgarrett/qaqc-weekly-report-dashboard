import type { UpdateInfo } from '../types'
import { isNewer } from '../utils/semver'

export interface GitHubAsset {
  name: string
  url: string
  browser_download_url: string
}

interface GitHubRelease {
  tag_name: string
  body?: string
  assets?: GitHubAsset[]
}

export type SelectedUpdateAsset = Pick<
  UpdateInfo,
  | 'downloadUrl'
  | 'assetApiUrl'
  | 'assetName'
  | 'downloadKind'
  | 'fallbackDownloadUrl'
  | 'fallbackAssetApiUrl'
  | 'fallbackAssetName'
>

const TIMEOUT_MS = 7000

export function selectUpdateAsset(assets: GitHubAsset[] | undefined): SelectedUpdateAsset | null {
  const htmlAsset = assets?.find((asset) => asset.name.toLowerCase().endsWith('.html'))
  if (!htmlAsset) return null

  const gzipAsset = assets?.find((asset) => asset.name.toLowerCase().endsWith('.html.gz'))
  if (!gzipAsset) {
    return {
      downloadUrl: htmlAsset.browser_download_url,
      assetApiUrl: htmlAsset.url,
      assetName: htmlAsset.name,
      downloadKind: 'html',
    }
  }

  return {
    downloadUrl: gzipAsset.browser_download_url,
    assetApiUrl: gzipAsset.url,
    assetName: gzipAsset.name,
    downloadKind: 'gzip-html',
    fallbackDownloadUrl: htmlAsset.browser_download_url,
    fallbackAssetApiUrl: htmlAsset.url,
    fallbackAssetName: htmlAsset.name,
  }
}

const rawBase = `https://raw.githubusercontent.com/${__GITHUB_REPO__}`

async function request(url: string, options: RequestInit = {}): Promise<Response> {
  const controller = new AbortController()
  const timer = window.setTimeout(() => controller.abort(), TIMEOUT_MS)
  try {
    const response = await fetch(url, { ...options, cache: 'no-store', signal: controller.signal })
    if (!response.ok) throw new Error(`Update check failed: HTTP ${response.status}`)
    return response
  } finally {
    window.clearTimeout(timer)
  }
}

function newerVersion(version: string): boolean {
  if (typeof version !== 'string' || !/^\d+\.\d+\.\d+$/.test(version)) throw new Error('Invalid update version')
  return isNewer(version, __APP_VERSION__)
}

function taggedHtml(tag: string): string {
  return `${rawBase}/${tag}/release/QAQC-Weekly-Report-Dashboard.html`
}

async function checkManifest(): Promise<UpdateInfo | null> {
  const response = await request(`${rawBase}/main/release/latest.json?check=${Date.now()}`)
  const { version, notes } = await response.json()
  if (!newerVersion(version)) return null

  // The main branch can move ahead of a published tag during a release.
  const rawDownloadUrl = taggedHtml(`v${version}`)
  await request(rawDownloadUrl, { method: 'HEAD' })
  return {
    version,
    releaseNotes: Array.isArray(notes) ? notes.join('\n') : '',
    rawDownloadUrl,
    downloadUrl: rawDownloadUrl,
    assetApiUrl: rawDownloadUrl,
    assetName: `QAQC-Weekly-Report-Dashboard-v${version}.html`,
    downloadKind: 'html',
  }
}

export async function checkForUpdate(): Promise<UpdateInfo | null> {
  try {
    return await checkManifest()
  } catch {
    const response = await request(`https://api.github.com/repos/${__GITHUB_REPO__}/releases/latest`, {
      headers: { Accept: 'application/vnd.github+json' },
    })
    const release = (await response.json()) as GitHubRelease
    const version = release.tag_name.replace(/^v/, '')
    if (!newerVersion(version)) return null
    const selectedAsset = selectUpdateAsset(release.assets)
    if (!selectedAsset) throw new Error('No packaged HTML available')
    return {
      version,
      releaseNotes: release.body ?? '',
      rawDownloadUrl: taggedHtml(release.tag_name),
      ...selectedAsset,
    }
  }
}
