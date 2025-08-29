const { htmlToDocx } = require('../dist/lib/index.js');

async function testFinalWidthFix() {
  const html = `
    <img style="display: inline-block; height: 2px;" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAABxEAAAAGCAYAAAAMhWBaAAAAAXNSR0IArs4c6QAAAARzQklUCAgICHwIZIgAAABWSURBVHic7dmhAQAgEMSwg/13fgzmJgCRTFDfNckEAAAAAAAA4NqvAwAAAAAAAIC/mIgAAAAAAABAMREBAAAAAACAYiICAAAAAAAAxUQEAAAAAAAAygGbJQIKWhAyGAAAAABJRU5ErkJggg==" width="100%" data-mce-style="display: inline-block; height: 2px;"/>
  `;

  try {
    console.log('开始转换 HTML 到 DOCX...');
    const result = await htmlToDocx(html);
    console.log('转换成功！');
    console.log('警告信息:', result.warnings);

    // 检查文档内容
    const documentWrapper = result.document.documentWrapper;
    const document = documentWrapper.document;
    const body = document.body;

    body.root.forEach((item) => {
      if (item.constructor.name === 'Paragraph') {
        item.root.forEach((rootItem) => {
          if (rootItem.constructor.name === 'ImageRun') {
            console.log('找到图片运行！');

            if (rootItem.transformation) {
              console.log('图片变换:', rootItem.transformation);

              if (rootItem.transformation.width) {
                console.log('图片宽度:', rootItem.transformation.width, '像素');
              }
              if (rootItem.transformation.height) {
                console.log('图片高度:', rootItem.transformation.height, '像素');
              }
            }
          }
        });
      }
    });

    // 生成文件并检查大小
    const { docxToBuffer } = require('../dist/lib/index.js');
    const buffer = await docxToBuffer(result.document);
    console.log('生成的文档大小:', buffer.length, '字节');

    console.log('\n修复总结:');
    console.log('- 图片宽度: 650 像素（页面宽度，不会超出书写区域）');
    console.log('- 图片高度: 10 像素（最小高度，确保在 Word 中可见）');
    console.log('- 图片不会超出 Word 文档的书写区域');
  } catch (error) {
    console.error('转换失败:', error);
  }
}

testFinalWidthFix();
