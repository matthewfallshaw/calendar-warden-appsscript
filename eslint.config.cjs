const tseslint = require('@typescript-eslint/eslint-plugin');
const tsparser = require('@typescript-eslint/parser');

module.exports = [
  {
    files: ['**/*.ts'],
    languageOptions: {
      parser: tsparser,
      parserOptions: {
        project: './tsconfig.json',
        tsconfigRootDir: __dirname,
      },
    },
    plugins: {
      '@typescript-eslint': tseslint,
    },
    rules: {
      ...tseslint.configs.recommended.rules,
      '@typescript-eslint/no-unused-vars': 'warn', // Many unused functions in GAS are called by triggers
      '@typescript-eslint/no-explicit-any': 'warn',
      'max-len': ['error', { code: 100 }],
      '@typescript-eslint/no-unsafe-declaration-merging': 'off', // Common pattern in GAS for extending built-in types
    },
  },
  {
    files: ['**/*.js'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'script', // Not module for GAS compatibility
    },
  },
];