'use strict';

const path = require('path');
const webpack = require('webpack');

module.exports = (_env, argv) => {
    const production = argv.mode === 'production';

    // One bundle for desktop and web: the webworker build only uses workspace.fs and has no Node requires.
    const hostConfig = {
        name: 'host',
        mode: production ? 'production' : 'none',
        devtool: production ? false : 'source-map',
        performance: { hints: false },
        target: 'webworker',
        entry: './src/extension.ts',
        output: {
            path: path.resolve(__dirname, 'dist'),
            filename: 'extension.js',
            libraryTarget: 'commonjs2',
            // dist/webview belongs to the webview build
            clean: { keep: /^webview\// },
            devtoolModuleFilenameTemplate: '../[resource-path]'
        },
        externals: {
            vscode: 'commonjs vscode'
        },
        resolve: {
            mainFields: ['browser', 'module', 'main'],
            extensions: ['.ts', '.js'],
            fallback: {
                assert: require.resolve('assert'),
                path: require.resolve('path-browserify')
            }
        },
        module: {
            rules: [
                {
                    test: /\.ts$/,
                    exclude: [/node_modules/, path.resolve(__dirname, 'src', 'webview')],
                    use: [
                        {
                            loader: 'ts-loader',
                            // tsconfig is a type-check-only config (noEmit, .ts import specifiers); the host bundle emits CommonJS
                            options: {
                                onlyCompileBundledFiles: true,
                                compilerOptions: { noEmit: false, allowImportingTsExtensions: false }
                            }
                        }
                    ]
                }
            ]
        },
        plugins: [new webpack.ProvidePlugin({ process: require.resolve('process/browser.js') })]
    };

    // The webview bundles are classic scripts. pdf.js and its worker are baked into dist/webview/pdf.js:
    // the worker source is inlined as a string and becomes a same-origin blob worker at runtime.
    // dist/webview/word.js carries the .docx and .doc readers and fflate.
    const webviewConfig = {
        name: 'webview',
        mode: production ? 'production' : 'none',
        devtool: production ? false : 'source-map',
        performance: { hints: false },
        target: 'web',
        entry: {
            pdf: './src/webview/pdf.ts',
            word: './src/webview/word.ts'
        },
        output: {
            path: path.resolve(__dirname, 'dist/webview'),
            filename: '[name].js',
            iife: true,
            // style.css is emitted by scripts/build-styles.js
            clean: { keep: /^style\.css$/ },
            devtoolModuleFilenameTemplate: '../../[resource-path]'
        },
        resolve: {
            mainFields: ['browser', 'module', 'main'],
            extensions: ['.ts', '.js', '.mjs'],
            // The UMD build of fflate probes for Node workers inside a try block.
            fallback: { worker_threads: false },
            alias: {
                'pdfjs-dist$': path.resolve(__dirname, 'node_modules/pdfjs-dist/build/pdf.min.mjs')
            }
        },
        module: {
            // pdf.js keeps a Node.js code path behind dynamic imports that never run in a webview.
            exprContextCritical: false,
            rules: [
                {
                    // types are checked by tsc; webpack only strips them and keeps ES modules
                    test: /\.ts$/,
                    include: path.resolve(__dirname, 'src', 'webview'),
                    use: [
                        {
                            loader: 'ts-loader',
                            options: {
                                transpileOnly: true,
                                compilerOptions: { module: 'esnext', noEmit: false, allowImportingTsExtensions: false }
                            }
                        }
                    ]
                },
                {
                    test: /pdf\.worker\.min\.mjs$/,
                    type: 'asset/source'
                }
            ]
        }
    };

    return [hostConfig, webviewConfig];
};
