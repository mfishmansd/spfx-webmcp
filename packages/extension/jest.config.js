// Plain Jest rather than the Heft plugin, which cannot transform the ES modules PnPjs ships.
module.exports = {
  testEnvironment: '<rootDir>/test/environment.js',
  testEnvironmentOptions: { url: 'https://contoso.sharepoint.com/sites/hr/SitePages/Welcome.aspx' },
  testMatch: ['<rootDir>/test/**/*.test.ts'],
  transform: {
    '^.+\\.(t|j)sx?$': ['@swc/jest', { jsc: { parser: { syntax: 'typescript', tsx: true }, target: 'es2020' } }]
  },
  transformIgnorePatterns: ['/node_modules/(?!(@pnp|spfx-webmcp|@cfworker)/)'],
  // Other suites' build output contains package.json copies.
  modulePathIgnorePatterns: ['<rootDir>/(lib|temp|dist|release)/'],
  clearMocks: true
};
