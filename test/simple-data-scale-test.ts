const { htmlToDocx } = require('../dist/lib/index.js');

async function testSimpleDataScale() {
  const html = `
    <p data-scale="55">测试文本</p>
  `;

  try {
    const result = await htmlToDocx(html);
    console.log('转换成功！');
    console.log('警告信息:', result.warnings);

    // 检查文档内容
    const documentWrapper = result.document.documentWrapper;
    const document = documentWrapper.document;
    const body = document.body;

    console.log('Body root 长度:', body.root.length);

    body.root.forEach((item, index) => {
      if (item.constructor.name === 'Paragraph') {
        console.log(`\n=== 段落 ${index} ===`);

        item.root.forEach((rootItem, rootIndex) => {
          if (rootItem.constructor.name === 'TextRun') {
            console.log(`\n--- 文本运行 ${rootIndex} ---`);

            // 检查 properties
            if (rootItem.properties) {
              console.log('Properties root 长度:', rootItem.properties.root.length);

              rootItem.properties.root.forEach((prop, propIndex) => {
                console.log(`  属性 ${propIndex}:`, prop.constructor.name, prop.rootKey);

                // 检查字符间距缩放属性
                if (prop.rootKey === 'w:w') {
                  console.log('  字符间距缩放属性:', prop);
                  if (prop.root && prop.root.length > 0 && prop.root[0].root) {
                    console.log('  缩放值:', prop.root[0].root.val);
                  }
                }
              });
            }

            // 检查文本内容
            rootItem.root.forEach((rootChild) => {
              if (rootChild.constructor.name === 'Text') {
                console.log(`  文本内容: "${rootChild.root[0]}"`);
              }
            });
          }
        });
      }
    });
  } catch (error) {
    console.error('转换失败:', error);
  }
}

testSimpleDataScale();
