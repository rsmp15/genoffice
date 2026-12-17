// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { defaultAiSettings } from '@genoffice/ai-provider'
import { Home } from '../src/renderer/src/Home'
import { LocaleProvider } from '../src/renderer/src/locale'
import type { RecentEntry } from '../src/shared/home-api'

let root: Root
let container: HTMLDivElement
const files: RecentEntry[] = [
  {
    path: '/fixtures/brief.docx',
    name: 'brief.docx',
    ext: 'docx',
    mtimeMs: 1,
    sizeBytes: 10,
    starred: true,
  },
  {
    path: '/fixtures/budget.xlsx',
    name: 'budget.xlsx',
    ext: 'xlsx',
    mtimeMs: 2,
    sizeBytes: 20,
    starred: false,
  },
]
const page = (starred: boolean) =>
  vi.fn(async (query: { ext?: string; limit?: number }) => {
    const entries = files.filter(
      (file) => (!starred || file.starred) && (!query.ext || file.ext === query.ext),
    )
    return {
      entries: query.limit === 0 ? [] : entries,
      total: entries.length,
      totalAll: entries.length,
      offset: 0,
    }
  })

beforeEach(async () => {
  HTMLElement.prototype.scrollTo = vi.fn()
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal(
    'fetch',
    vi.fn(() => {
      throw new Error('No network in navigation tests')
    }),
  )
  window.aiOffice = {
    folderRoots: async () => [],
    onFolderChanged: () => () => {},
    recents: page(false),
    starred: page(true),
    starredGroups: async () => [],
    accountStatus: async () => ({ loggedIn: false }),
    onOpenSettings: () => () => {},
    onAccountLogin: () => () => {},
    kbList: async () => [],
    aiGetSettings: async () => defaultAiSettings(),
    aiGskStatus: async () => ({ loggedIn: false }),
    onAiSettingsChanged: () => () => {},
  } as unknown as Window['aiOffice']
  container = document.createElement('div')
  document.body.append(container)
  root = createRoot(container)
  await act(async () =>
    root.render(createElement(LocaleProvider, { initial: 'en', children: createElement(Home) })),
  )
})
afterEach(async () => {
  await act(async () => root.unmount())
  container.remove()
  vi.unstubAllGlobals()
})
function nav(label: string): HTMLButtonElement {
  return [...container.querySelectorAll<HTMLButtonElement>('.sidebar-nav button')].find(
    (button) => button.querySelector('.nav-label')?.textContent === label,
  )!
}
async function click(button: HTMLButtonElement) {
  expect(button).toBeTruthy()
  await act(async () => button.click())
}
function selected(): string[] {
  return [...container.querySelectorAll('.sidebar-nav .active .nav-label')].map(
    (label) => label.textContent!,
  )
}

describe('Home sidebar navigation', () => {
  it.each(['Recent', 'Starred'])('shows only Ask AI as selected after leaving %s', async (from) => {
    await click(nav(from))
    expect(selected()).toEqual([from])
    await click(nav('Ask AI'))
    expect(container.querySelector('.kb-ask')).not.toBeNull()
    expect(selected()).toEqual(['Ask AI'])
    expect(nav('Ask AI').getAttribute('aria-current')).toBe('page')
    expect(nav(from).hasAttribute('aria-current')).toBe(false)
    expect(fetch).not.toHaveBeenCalled()
    await click(nav(from))
    expect(selected()).toEqual([from])
    expect(nav(from).getAttribute('aria-current')).toBe('page')
    expect(container.querySelector('.kb-ask')).toBeNull()
    expect(container.querySelector('.content')?.textContent).toContain('brief.docx')
    if (from === 'Starred')
      expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
  })

  it('keeps the file-type filter when returning from Ask AI', async () => {
    const docs = [...container.querySelectorAll<HTMLButtonElement>('.filter-pill')].find(
      (button) => button.textContent === 'Docs',
    )!
    await click(docs)
    expect(container.querySelector('.content')?.textContent).toContain('brief.docx')
    expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
    await click(nav('Ask AI'))
    expect(selected()).toEqual(['Ask AI'])
    await click(nav('Recent'))
    expect(container.querySelector('.filter-pill.active')?.textContent).toBe('Docs')
    expect(container.querySelector('.content')?.textContent).toContain('brief.docx')
    expect(container.querySelector('.content')?.textContent).not.toContain('budget.xlsx')
    expect(window.aiOffice.recents).toHaveBeenLastCalledWith(
      expect.objectContaining({ ext: 'docx' }),
    )
  })
})

describe('Home file search keyboard navigation', () => {
  let input: HTMLInputElement
  const results = {
    hits: files.map((file) => ({ ...file, snippet: null, needles: [] })),
    total: files.length,
    index: { indexed: files.length, pending: 0, scanning: false },
  }

  beforeEach(() => {
    vi.useFakeTimers()
    HTMLElement.prototype.scrollIntoView = vi.fn()
    window.aiOffice.searchFiles = vi.fn(async () => results)
    window.aiOffice.rerankSearch = vi.fn(async () => null)
    window.aiOffice.openPath = vi.fn(async () => {})
    input = container.querySelector<HTMLInputElement>('.file-search input')!
    act(() => input.focus())
  })

  afterEach(() => {
    vi.useRealTimers()
    Reflect.deleteProperty(HTMLElement.prototype, 'scrollIntoView')
  })

  function typeQuery(value: string) {
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  }

  function key(key: string, options: KeyboardEventInit = {}) {
    const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options })
    act(() => {
      input.dispatchEvent(event)
    })
    return event.defaultPrevented
  }

  async function advance(ms: number) {
    await act(async () => {
      await vi.advanceTimersByTimeAsync(ms)
    })
  }

  function selectedName() {
    const id = input.getAttribute('aria-activedescendant')
    return id && document.getElementById(id)?.querySelector('.search-name')?.textContent
  }

  it('wraps in both directions and opens the same file after reranking', async () => {
    window.aiOffice.rerankSearch = async () => ({
      order: files.map((f) => f.path).reverse(),
      scores: {},
    })
    typeQuery('fixtures')
    await advance(150)
    expect(selectedName()).toBe('brief.docx')
    expect(key('ArrowUp')).toBe(true)
    expect(selectedName()).toBe('budget.xlsx')
    key('ArrowDown')
    expect(selectedName()).toBe('brief.docx')
    key('ArrowDown')
    await advance(600)
    expect(container.querySelector('.search-name')?.textContent).toBe('budget.xlsx')
    expect(selectedName()).toBe('budget.xlsx')
    expect(document.activeElement).toBe(input)
    key('Enter')
    expect(window.aiOffice.openPath).toHaveBeenCalledExactlyOnceWith('/fixtures/budget.xlsx')
    key('Escape')
    expect(input.value).toBe('')
    expect(selectedName()).toBeNull()
  })

  it('leaves IME and modified keys alone and never opens results for an old query', async () => {
    typeQuery('fixtures')
    await advance(150)
    expect(key('Enter', { isComposing: true })).toBe(false)
    expect(key('ArrowDown', { shiftKey: true })).toBe(false)
    expect(selectedName()).toBe('brief.docx')
    typeQuery('missing')
    expect(key('Enter')).toBe(false)
    expect(selectedName()).toBeNull()
    expect(window.aiOffice.openPath).not.toHaveBeenCalled()
  })

  it('ignores an in-flight reply that arrives during the next debounce', async () => {
    const pending = Promise.withResolvers<typeof results>()
    vi.mocked(window.aiOffice.searchFiles).mockReturnValueOnce(pending.promise)
    typeQuery('fixtures')
    await advance(150)
    typeQuery('missing')
    await act(async () => pending.resolve(results))
    expect(selectedName()).toBeNull()
    key('Enter')
    expect(window.aiOffice.openPath).not.toHaveBeenCalled()
  })
})
