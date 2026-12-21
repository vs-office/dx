import js from '@eslint/js';
import globals from 'globals';
import tseslint from 'typescript-eslint';
import { importX } from 'eslint-plugin-import-x';

export default tseslint.config(
    {
        ignores: [
            'dist/**',
            'out/**',
            'node_modules/**',
            'media/vendor/**',
            'media/pdfjs/**',
            'docs/**',
            '.vscode-test/**',
            '**/*.vsix',
            '**/*.d.ts'
        ]
    },
    js.configs.recommended,
    importX.flatConfigs.recommended,

    // Host extension and webview: strict, type-aware, no `any` in any form.
    {
        files: ['src/**/*.ts'],
        extends: [...tseslint.configs.recommendedTypeChecked, importX.flatConfigs.typescript],
        languageOptions: { parserOptions: { projectService: true, tsconfigRootDir: import.meta.dirname } },
        rules: {
            '@typescript-eslint/no-explicit-any': 'error',
            '@typescript-eslint/no-unsafe-assignment': 'error',
            '@typescript-eslint/no-unsafe-member-access': 'error',
            '@typescript-eslint/no-unsafe-call': 'error',
            '@typescript-eslint/no-unsafe-return': 'error',
            '@typescript-eslint/no-unsafe-argument': 'error',
            '@typescript-eslint/no-non-null-assertion': 'error',
            '@typescript-eslint/ban-ts-comment': [
                'error',
                {
                    'ts-expect-error': 'allow-with-description',
                    'ts-ignore': true,
                    'ts-nocheck': true,
                    minimumDescriptionLength: 10
                }
            ],
            '@typescript-eslint/consistent-type-assertions': [
                'error',
                { assertionStyle: 'as', objectLiteralTypeAssertions: 'never' }
            ],
            '@typescript-eslint/consistent-type-imports': 'error',
            '@typescript-eslint/no-unused-vars': ['error', { argsIgnorePattern: '^_', caughtErrors: 'none' }],
            '@typescript-eslint/no-floating-promises': 'error',
            'no-restricted-syntax': [
                'error',
                {
                    selector: 'TSAsExpression > TSAsExpression[typeAnnotation.type="TSUnknownKeyword"]',
                    message: 'Double cast through unknown is banned: fix the types or narrow with a type guard.'
                },
                {
                    selector: 'PropertyDefinition[definite=true]',
                    message:
                        'Definite assignment (`field!: T`) tells the compiler a field is set without proof: initialise it in the constructor, give it a default, or make it `T | undefined`.'
                }
            ],
            eqeqeq: ['error', 'always'],
            // control characters are matched on purpose (XML escaping, binary format checks)
            'no-control-regex': 'off',
            'no-console': 'error',
            'import-x/no-unresolved': 'off'
        }
    },

    {
        // the webview logs timings to the webview devtools console
        files: ['src/webview/**/*.ts'],
        rules: { 'no-console': 'off' }
    },

    {
        // Tests fake large external APIs (VS Code, DOM); a double cast through unknown is allowed there, `any` is not.
        files: ['src/test/**/*.ts'],
        rules: {
            'no-console': 'off',
            'no-restricted-syntax': 'off',
            // node:test registers tests; the returned promise is reported by the runner itself
            '@typescript-eslint/no-floating-promises': [
                'error',
                {
                    allowForKnownSafeCalls: [
                        { from: 'package', package: 'node:test', name: ['test', 'it', 'describe'] }
                    ]
                }
            ]
        }
    },

    {
        files: ['test/**/*.js', 'scripts/**/*.js', 'webpack.config.js'],
        languageOptions: {
            ecmaVersion: 2022,
            sourceType: 'commonjs',
            globals: { ...globals.node, TextDecoder: 'readonly', TextEncoder: 'readonly' }
        },
        rules: {
            eqeqeq: ['error', 'always'],
            'no-console': 'off'
        }
    }
);
