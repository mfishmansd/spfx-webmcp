import { fireEvent, screen } from '@testing-library/react';
import { createToolRegistry, type ToolRegistry } from 'spfx-webmcp';
import { parseSettings, type WebMcpProperties } from '../src/settings';
import { startWebMcp } from '../src/startWebMcp';
import { createStandardTools } from '../src/tools';
import { context } from './fakeSharePoint';

const READ_TOOLS = [
  'sp.list.getSchema',
  'sp.list.query',
  'sp.news.list',
  'sp.page.getCurrent',
  'sp.page.getMetadata',
  'sp.search.query',
  'sp.site.getAccess',
  'sp.site.getInfo',
  'sp.site.getSharing',
  'sp.user.checkPermission',
  'sp.user.resolve'
];

describe('startWebMcp', () => {
  let registry: ToolRegistry;
  let warn: jest.Mock;
  let loadPolyfill: jest.Mock;

  const start = (properties?: WebMcpProperties): (() => void) =>
    startWebMcp({
      registry,
      owner: 'extension',
      settings: parseSettings(properties),
      tools: createStandardTools(context),
      loadPolyfill,
      warn
    });
  const names = (): string[] => registry.list().map((tool) => tool.name);

  beforeEach(() => {
    registry = createToolRegistry();
    warn = jest.fn();
    loadPolyfill = jest.fn().mockResolvedValue(undefined);
    document.head.innerHTML = '';
  });

  it('offers only read tools when there is no allowlist', () => {
    start();
    expect(names()).toEqual(READ_TOOLS);
  });

  it('offers exactly the tools on the allowlist', () => {
    start({ enabledTools: ['sp.list.addItem', 'sp.site.getInfo', 'sp.typo'] });
    expect(names()).toEqual(['sp.list.addItem', 'sp.site.getInfo']);
    expect(warn).toHaveBeenCalledWith(expect.stringContaining('sp.typo'));
  });

  it.each([[[]], [null], ['sp.list.addItem'], [{}]])('offers nothing for the allowlist %j', (enabledTools) => {
    start({ enabledTools: enabledTools as unknown as string[] });
    expect(names()).toEqual([]);
  });

  it('keeps one working set when SharePoint starts it twice without disposing', () => {
    const stopFirst = start();
    const stopSecond = start();
    stopFirst();
    expect(names()).toEqual(READ_TOOLS);
    stopSecond();
    expect(names()).toEqual([]);
  });

  it('drops tools that the new settings no longer allow when it is started again', () => {
    start({ enabledTools: ['sp.list.addItem', 'sp.site.getInfo'] });
    start({ enabledTools: ['sp.site.getInfo'] });
    expect(names()).toEqual(['sp.site.getInfo']);
  });

  it('asks in a dialog before a write tool runs', async () => {
    const execute = jest.fn();
    const stop = start();
    registry.register(
      { name: 'other.write', description: 'Writes.', access: 'write', inputSchema: { type: 'object' }, execute },
      { owner: 'other' }
    );
    const result = registry.execute('other.write');
    fireEvent.click(await screen.findByText('Cancel'));
    expect(await result).toMatchObject({ error: { code: 'USER_DECLINED' } });
    expect(execute).not.toHaveBeenCalled();
    stop();
    expect(await registry.execute('other.write')).toMatchObject({ error: { code: 'CONFIRMATION_UNAVAILABLE' } });
  });

  it('keeps going when another solution already took a name', () => {
    registry.register(createStandardTools(context)[0], { owner: 'other' });
    start();
    expect(names()).toEqual(READ_TOOLS);
    expect(warn).toHaveBeenCalledWith(expect.stringContaining('already registered by "other"'));
  });

  it('adds each origin trial token once', () => {
    start({ originTrialTokens: ['token-a'] });
    start({ originTrialTokens: ['token-a', 'token-b'] });
    const metas = document.head.querySelectorAll<HTMLMetaElement>('meta[http-equiv="origin-trial"]');
    expect(Array.from(metas, (meta) => meta.content)).toEqual(['token-a', 'token-b']);
  });

  it('loads the polyfill only when asked to', async () => {
    start();
    expect(loadPolyfill).not.toHaveBeenCalled();
    const connect = jest.spyOn(registry, 'connectBrowser');
    start({ usePolyfill: true });
    await Promise.resolve();
    expect(loadPolyfill).toHaveBeenCalledTimes(1);
    expect(connect).toHaveBeenCalled();
  });
});

describe('parseSettings', () => {
  it.each([undefined, true, 'false', 0, null])('keeps confirmation on for %p', (confirmWrites) => {
    expect(parseSettings({ confirmWrites } as WebMcpProperties).confirmWrites).toBe(true);
  });

  it('turns confirmation off only for false', () => {
    expect(parseSettings({ confirmWrites: false }).confirmWrites).toBe(false);
  });

  it.each([
    [undefined, 120_000],
    [-1, 120_000],
    ['5', 120_000],
    [30, 30_000],
    [99_999, 600_000]
  ])('reads a timeout of %p seconds as %p ms', (confirmationTimeoutSeconds, expected) => {
    expect(parseSettings({ confirmationTimeoutSeconds } as WebMcpProperties).confirmationTimeoutMs).toBe(expected);
  });
});
