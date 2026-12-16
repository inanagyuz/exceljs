const js = require('@eslint/js');
const globals = require('globals');
const node = require('eslint-plugin-n');
const imports = require('eslint-plugin-import-x');

// Keep existing node/* directives working with eslint-plugin-n.
const nodeRules = Object.fromEntries(
  Object.entries(node.configs.recommended.rules).map(([key, value]) => [key.replace(/^n\//, 'node/'), value])
);

module.exports = [
  {ignores: ['build/', 'dist/', 'out/', 'tmp/', 'spec/manual/public/']},
  js.configs.recommended,
  {
    plugins: {node, 'import-x': imports},
    languageOptions: {
      sourceType: 'commonjs',
      globals: {...globals.node, ...globals.mocha},
    },
    linterOptions: {reportUnusedDisableDirectives: false},
    rules: {
      ...imports.configs.recommended.rules,
      ...nodeRules,
      'arrow-parens': ['error', 'as-needed'],
      'comma-dangle': ['error', {arrays: 'always-multiline', objects: 'always-multiline', functions: 'never'}],
      'max-len': ['error', {code: 120, ignoreComments: true, ignoreStrings: true}],
      'no-console': ['error', {allow: ['warn']}],
      'no-mixed-operators': ['error', {allowSamePrecedence: true}],
      'no-prototype-builtins': 'off',
      'no-restricted-syntax': ['error', 'ForInStatement', 'LabeledStatement', 'WithStatement'],
      'no-trailing-spaces': ['error', {skipBlankLines: true}],
      'no-unused-vars': ['error', {args: 'none', caughtErrors: 'none', ignoreRestSiblings: true}],
      'no-unassigned-vars': 'warn',
      'no-useless-assignment': 'warn',
      'no-use-before-define': ['error', {variables: false, classes: false, functions: false}],
      'node/process-exit-as-throw': 'off',
      'object-curly-spacing': ['error', 'never'],
      'prefer-destructuring': ['warn', {array: false, object: true}],
      quotes: ['error', 'single', {avoidEscape: true}],
      semi: ['error', 'always'],
      'space-before-function-paren': ['error', {anonymous: 'never', named: 'never', asyncArrow: 'always'}],
    },
  },
  {
    files: ['spec/**/*.js'],
    languageOptions: {globals: {verquire: 'readonly', expect: 'readonly'}},
    rules: {'max-len': 'off', 'no-sparse-arrays': 'off'},
  },
  {
    files: ['test/**/*.js', 'scripts/**/*.js', 'benchmark.js'],
    rules: {'max-len': 'off', 'no-console': 'off', 'node/no-process-exit': 'off'},
  },
  {
    files: ['scripts/browser-crypto.js', 'spec/end-to-end/express.spec.js'],
    rules: {
      'node/no-unsupported-features/node-builtins': ['error', {
        ignores: ['crypto', 'fetch', 'stream.Readable.fromWeb'],
      }],
    },
  },
  {files: ['**/*.mjs'], languageOptions: {sourceType: 'module'}},
];
