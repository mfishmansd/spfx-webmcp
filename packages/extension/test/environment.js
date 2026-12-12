const { TestEnvironment } = require('jest-environment-jsdom');

/** jsdom has no fetch API, so lend it Node's response types. Tests provide `fetch` itself. */
module.exports = class extends TestEnvironment {
  async setup() {
    await super.setup();
    Object.assign(this.global, { Headers, Request, Response });
  }
};
