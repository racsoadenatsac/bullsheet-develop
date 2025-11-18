const devCerts = require("office-addin-dev-certs");
const { CleanWebpackPlugin } = require("clean-webpack-plugin");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const ExtractTextPlugin = require('extract-text-webpack-plugin');
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require('webpack');

const urlDev="https://localhost:3000/";
const urlProd="https://www.bullsheet.ai/"; // CHANGE THIS TO YOUR PRODUCTION DEPLOYMENT LOCATION

module.exports = async (env, options)  => {
  const dev = options.mode === "development";
  const buildType = dev ? "dev" : "prod";
  const config = {
    devtool: "source-map",
    entry: {
    vendor: [
        'react',
        'react-dom',
        'core-js',
        'office-ui-fabric-react'
    ],
    polyfill: 'babel-polyfill',
    taskpane: [
      'react-hot-loader/patch',
      './src/taskpane/index.js',
    ],
    commands: './src/commands/commands.js'
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"]
    },
    module: {
      rules: [
        {
          test: /\.jsx?$/,
          use: [
              'react-hot-loader/webpack',
              'babel-loader',
          ],
          exclude: /node_modules/
        },
        {
          test: /\.css$/,
          use: ['style-loader', 'css-loader']
        },
        {
          test: /\.(png|jpg|jpeg|gif)$/,
          loader: "file-loader",
          options: {
            name: '[path][name].[ext]',
          }
        }
      ]
    },
    plugins: [
      new CleanWebpackPlugin(),
      new CopyWebpackPlugin({
        patterns: [
        {
          to: "taskpane.css",
          from: "./src/taskpane/taskpane.css"
        },
        {
          to: "[name]." + buildType + ".[ext]",
          from: "manifest*.xml",
          transform(content) {
            if (dev) {
              return content;
            } else {
              return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
            }
          }
        }
      ]}),
      new ExtractTextPlugin('[name].[hash].css'),
      new HtmlWebpackPlugin({
        filename: "index.html",
          template: './src/taskpane/index.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane1.html",
          template: './src/taskpane/taskpane1.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane2.html",
          template: './src/taskpane/taskpane2.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane3.html",
          template: './src/taskpane/taskpane3.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "ready.html",
          template: './src/taskpane/ready.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "error.html",
          template: './src/taskpane/error.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
        filename: "sendemail.html",
          template: './src/taskpane/sendemail.html',
          chunks: ['taskpane', 'vendor', 'polyfill']
      }),
      new HtmlWebpackPlugin({
          filename: "commands.html",
          template: "./src/commands/commands.html",
          chunks: ["commands"]
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"]
      })
    ],
    devServer: {
      hot: true,
      headers: {
        "Access-Control-Allow-Origin": "*"
      },
      https: (options.https !== undefined) ? options.https : await devCerts.getHttpsServerOptions(),
      port: process.env.npm_package_config_dev_server_port || 3000
    }
  };

  return config;
};
