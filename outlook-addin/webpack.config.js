const path = require('path');
const HtmlWebpackPlugin = require('html-webpack-plugin');
const CopyWebpackPlugin = require('copy-webpack-plugin');

module.exports = {
  mode: 'development',
  entry: {
    taskpane: './src/taskpane/taskpane.js'
  },
  output: {
    path: path.resolve(__dirname, 'dist'),
    filename: '[name].js',
    clean: true
  },
  module: {
    rules: [
      {
        test: /\.css$/,
        use: ['style-loader', 'css-loader']
      }
    ]
  },
  plugins: [
    new HtmlWebpackPlugin({
      template: './src/taskpane/taskpane.html',
      filename: 'taskpane/taskpane.html',
      chunks: ['taskpane']
    }),
    new HtmlWebpackPlugin({
      template: './src/function.html',
      filename: 'function.html',
      chunks: []
    }),
    new HtmlWebpackPlugin({
      template: './support.html',
      filename: 'support/index.html',
      chunks: []
    }),
    new CopyWebpackPlugin({
      patterns: [
        {
          from: 'src/taskpane/taskpane.css',
          to: 'taskpane/taskpane.css'
        },
        {
          from: 'manifest.xml',
          to: 'manifest.xml'
        },
        {
          from: 'assets',
          to: 'assets'
        }
      ]
    })
  ],
  devServer: {
    static: {
      directory: path.join(__dirname, 'dist'),
      serveIndex: true,
      watch: true
    },
    compress: true,
    port: 3000,
    https: false,
    hot: false,
    historyApiFallback: {
      rewrites: [
        { from: /^\/support$/, to: '/support/index.html' }
      ]
    },
    headers: {
      'Access-Control-Allow-Origin': '*'
    },
    allowedHosts: [
      'localhost',
      '.ngrok-free.app'
    ]
  },
  resolve: {
    extensions: ['.js', '.json']
  },
  devtool: 'eval-source-map'
}; 