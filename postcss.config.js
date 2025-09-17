module.exports = {
  plugins: [
    // Autoprefixer - 自动添加浏览器前缀
    require('autoprefixer')({
      overrideBrowserslist: [
        '> 1%',
        'last 2 versions',
        'not dead',
        'not ie <= 11'
      ],
      grid: true, // 启用CSS Grid支持
      flexbox: 'no-2009' // 禁用旧版flexbox语法
    }),
    
    // CSSnano - CSS压缩优化（仅在生产环境）
    ...(process.env.NODE_ENV === 'production' ? [
      require('cssnano')({
        preset: ['default', {
          // 保留重要的注释
          discardComments: {
            removeAll: false,
            removeAllButFirst: false
          },
          // 标准化空白
          normalizeWhitespace: true,
          // 合并规则
          mergeRules: true,
          // 压缩字体权重
          minifyFontValues: true,
          // 压缩选择器
          minifySelectors: true,
          // 移除未使用的CSS
          discardUnused: false, // 保持false以避免误删
          // 压缩颜色值
          colormin: true,
          // 压缩渐变
          minifyGradients: true,
          // 压缩参数
          minifyParams: true,
          // 标准化URL
          normalizeUrl: true,
          // 标准化Unicode
          normalizeUnicode: true,
          // 标准化字符串
          normalizeString: true,
          // 标准化重复样式
          normalizeRepeatStyle: true,
          // 标准化位置
          normalizePositions: true,
          // 标准化时间
          normalizeTiming: true,
          // 合并长手写属性
          mergeLonghand: true,
          // 转换为短手写属性
          convertValues: true,
          // 排序媒体查询
          sortMediaQueries: true
        }]
      })
    ] : []),
    
    // PostCSS Import - 处理@import语句
    require('postcss-import')({
      // 解析路径
      resolve: (id, basedir) => {
        // 支持从node_modules导入
        if (id.startsWith('~')) {
          return require.resolve(id.slice(1), { paths: [basedir] });
        }
        return id;
      }
    }),
    
    // PostCSS Nested - 支持嵌套CSS语法
    require('postcss-nested'),
    
    // PostCSS Custom Properties - CSS自定义属性支持
    require('postcss-custom-properties')({
      preserve: true, // 保留原始自定义属性
      importFrom: [
        // 可以从文件导入自定义属性
        // './src/styles/variables.css'
      ]
    }),
    
    // PostCSS Calc - 计算CSS calc()表达式
    require('postcss-calc')({
      precision: 3, // 计算精度
      preserve: false, // 不保留原始calc表达式
      warnWhenCannotResolve: true // 无法解析时警告
    }),
    
    // PostCSS Color Function - 颜色函数支持
    require('postcss-color-function'),
    
    // PostCSS Flexbugs Fixes - 修复flexbox相关bug
    require('postcss-flexbugs-fixes'),
    
    // PostCSS Media Minmax - 媒体查询范围语法
    require('postcss-media-minmax'),
    
    // PostCSS Custom Media - 自定义媒体查询
    require('postcss-custom-media')({
      importFrom: [
        // 可以从文件导入自定义媒体查询
        // './src/styles/media-queries.css'
      ]
    }),
    
    // PostCSS Preset Env - 使用现代CSS特性
    require('postcss-preset-env')({
      stage: 2, // 使用stage 2的特性
      features: {
        'nesting-rules': true, // 启用嵌套规则
        'custom-properties': true, // 启用自定义属性
        'custom-media-queries': true, // 启用自定义媒体查询
        'media-query-ranges': true, // 启用媒体查询范围
        'color-function': true, // 启用颜色函数
        'hexadecimal-alpha-notation': true, // 启用十六进制alpha记法
        'lab-function': true, // 启用lab颜色函数
        'logical-properties-and-values': false, // 禁用逻辑属性（兼容性考虑）
        'prefers-color-scheme-query': true, // 启用颜色方案查询
        'gap-properties': true, // 启用gap属性
        'overflow-shorthand': true, // 启用overflow简写
        'place-properties': true, // 启用place属性
        'focus-visible-pseudo-class': true, // 启用focus-visible伪类
        'focus-within-pseudo-class': true // 启用focus-within伪类
      },
      browsers: [
        '> 1%',
        'last 2 versions',
        'not dead',
        'not ie <= 11'
      ]
    })
  ]
};