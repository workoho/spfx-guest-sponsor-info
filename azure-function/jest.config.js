// Jest configuration for the Azure Function package.
//
// Tests live in test/, outside the tsconfig "include" (src/**), so tsc never
// compiles them into dist/ and they never ship in the deployment package.
/** @type {import('jest').Config} */
module.exports = {
  testEnvironment: 'node',
  roots: ['<rootDir>/test'],
  // Source imports use the emitted .js suffix (./releaseState.js); map it back
  // to the .ts file ts-jest compiles.
  moduleNameMapper: {
    '^(\\.{1,2}/.*)\\.js$': '$1',
  },
  transform: {
    '^.+\\.ts$': ['ts-jest', { tsconfig: '<rootDir>/tsconfig.test.json' }],
  },
  // Each test file resets module state itself; clearing mocks keeps call
  // counts from leaking between tests.
  clearMocks: true,
};
