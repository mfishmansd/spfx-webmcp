module.exports = {
  testEnvironment: 'jsdom',
  testMatch: ['<rootDir>/test/**/*.test.ts?(x)'],
  setupFiles: ['<rootDir>/test/setup.ts'],
  transform: {
    '^.+\\.(t|j)sx?$': ['@swc/jest', { jsc: { parser: { syntax: 'typescript', tsx: true }, target: 'es2020' } }]
  },
  transformIgnorePatterns: ['/node_modules/(?!(spfx-webmcp|@cfworker)/)'],
  modulePathIgnorePatterns: ['<rootDir>/(lib|temp|dist|release)/'],
  clearMocks: true
};
