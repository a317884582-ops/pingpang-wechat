const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
        Header, Footer, PageNumber, convertInchesToTwip } = require('docx');
const fs = require('fs');
const path = require('path');

// 高级配色方案 - 莫兰迪色系
const COLORS = {
  primary: "2C3E50",      // 深海蓝灰 - 主色
  secondary: "8B4513",    //  saddle brown - 强调色
  accent: "D4A574",       // 暖金 - 点缀
  text: "2C3E50",         // 正文色
  textLight: "7F8C8D",    // 次要文字
  bgLight: "F8F9FA",      // 浅灰背景
  bgWarm: "FDF6E3",       // 暖色背景
  border: "BDC3C7",       // 边框色
  white: "FFFFFF",
  red: "C0392B",
  blue: "2980B9",
  gold: "D4A017"
};

// 创建正文段落 - 高级版
function createParagraph(text, options = {}) {
  const {
    bold = false,
    size = 22,
    color = COLORS.text,
    alignment = AlignmentType.JUSTIFIED,
    spacing = { before: 160, after: 160, line: 380 },
    indent = { firstLine: 440 }
  } = options;
  
  return new Paragraph({
    alignment,
    spacing,
    indent,
    children: [new TextRun({
      text,
      bold,
      size,
      color,
      font: "Microsoft YaHei"
    })]
  });
}

// 创建章节标题 - 高级版（带装饰线）
function createChapterTitle(number, title) {
  return [
    new Paragraph({
      spacing: { before: 600, after: 100 },
      children: [
        new TextRun({ 
          text: number, 
          size: 32, 
          bold: true, 
          color: COLORS.accent, 
          font: "Microsoft YaHei" 
        })
      ]
    }),
    new Paragraph({
      spacing: { before: 100, after: 200 },
      border: {
        bottom: { color: COLORS.border, space: 1, value: BorderStyle.SINGLE, size: 8 }
      },
      children: [
        new TextRun({ 
          text: title, 
          size: 30, 
          bold: true, 
          color: COLORS.primary, 
          font: "Microsoft YaHei" 
        })
      ]
    })
  ];
}

// 创建小标题 - 高级版
function createSubTitle(text) {
  return new Paragraph({
    spacing: { before: 400, after: 200 },
    children: [
      new TextRun({ 
        text: "— ", 
        size: 24, 
        color: COLORS.accent, 
        font: "Microsoft YaHei" 
      }),
      new TextRun({ 
        text: text, 
        size: 24, 
        bold: true, 
        color: COLORS.secondary, 
        font: "Microsoft YaHei" 
      })
    ]
  });
}

// 创建分割线 - 高级版（更精致）
function createDivider() {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 400, after: 400 },
    children: [new TextRun({
      text: "· · · · ·",
      size: 20,
      color: COLORS.border,
      font: "Microsoft YaHei"
    })]
  });
}

// 创建引用框 - 高级版（更优雅）
function createQuote(text, author = "") {
  const children = [
    new TextRun({ 
      text: text, 
      italics: true, 
      size: 22, 
      color: COLORS.primary, 
      font: "Microsoft YaHei" 
    })
  ];
  if (author) {
    children.push(new TextRun({ text: "\n\n", size: 16 }));
    children.push(new TextRun({ 
      text: `—— ${author}`, 
      size: 18, 
      color: COLORS.textLight, 
      font: "Microsoft YaHei" 
    }));
  }
  
  return new Paragraph({
    spacing: { before: 300, after: 300, line: 380 },
    indent: { left: 720, right: 720 },
    border: {
      left: { color: COLORS.accent, space: 20, value: BorderStyle.SINGLE, size: 24 }
    },
    shading: { fill: COLORS.bgWarm, type: ShadingType.CLEAR },
    children
  });
}

// 创建重点色块 - 高级版（带圆角感）
function createHighlight(text, colorName = "red") {
  const colorMap = {
    red: COLORS.red,
    blue: COLORS.blue,
    gold: COLORS.gold
  };
  const accentColor = colorMap[colorName] || COLORS.red;
  
  return new Paragraph({
    spacing: { before: 240, after: 240, line: 360 },
    indent: { left: 600, right: 600 },
    border: {
      left: { color: accentColor, space: 16, value: BorderStyle.SINGLE, size: 28 },
      top: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 },
      bottom: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 },
      right: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 }
    },
    shading: { fill: COLORS.bgLight, type: ShadingType.CLEAR },
    children: [new TextRun({
      text,
      size: 22,
      bold: true,
      color: COLORS.primary,
      font: "Microsoft YaHei"
    })]
  });
}

// 创建结尾金句 - 高级版
function createEnding(text) {
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 600, after: 200 },
      children: [new TextRun({
        text: "· · ·",
        size: 20,
        color: COLORS.accent,
        font: "Microsoft YaHei"
      })]
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 600 },
      indent: { left: 480, right: 480 },
      children: [new TextRun({
        text,
        size: 26,
        bold: true,
        color: COLORS.primary,
        font: "Microsoft YaHei"
      })]
    })
  ];
}

// 构建文档
function buildDocument(data) {
  const children = [];
  
  // 顶部装饰线
  children.push(new Paragraph({
    spacing: { before: 200, after: 400 },
    border: {
      bottom: { color: COLORS.accent, space: 1, value: BorderStyle.SINGLE, size: 24 }
    },
    children: []
  }));
  
  // 主标题
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 },
    children: [new TextRun({
      text: data.title,
      size: 52,
      bold: true,
      color: COLORS.primary,
      font: "Microsoft YaHei"
    })]
  }));
  
  // 副标题
  if (data.subtitle) {
    children.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [new TextRun({
        text: data.subtitle,
        size: 32,
        color: COLORS.secondary,
        font: "Microsoft YaHei"
      })]
    }));
  }
  
  // 日期标签
  if (data.date) {
    children.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 400 },
      children: [new TextRun({
        text: data.date,
        size: 20,
        italics: true,
        color: COLORS.textLight,
        font: "Microsoft YaHei"
      })]
    }));
  }
  
  // 导语色块 - 高级版
  if (data.summary) {
    children.push(new Paragraph({
      spacing: { before: 200, after: 400, line: 380 },
      indent: { left: 600, right: 600 },
      border: {
        left: { color: COLORS.accent, space: 16, value: BorderStyle.SINGLE, size: 32 },
        top: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 },
        bottom: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 },
        right: { color: COLORS.border, space: 8, value: BorderStyle.SINGLE, size: 4 }
      },
      shading: { fill: COLORS.bgLight, type: ShadingType.CLEAR },
      children: [new TextRun({
        text: data.summary,
        size: 22,
        bold: true,
        color: COLORS.primary,
        font: "Microsoft YaHei"
      })]
    }));
  }
  
  // 遍历sections
  if (data.sections && Array.isArray(data.sections)) {
    data.sections.forEach(section => {
      switch (section.type) {
        case 'chapter':
          children.push(...createChapterTitle(section.number || '', section.title || ''));
          break;
        case 'subtitle':
          children.push(createSubTitle(section.text || ''));
          break;
        case 'paragraph':
          children.push(createParagraph(section.text || '', {
            indent: section.indent !== false ? { firstLine: 440 } : undefined
          }));
          break;
        case 'highlight':
          children.push(createHighlight(section.text || '', section.color || 'red'));
          break;
        case 'quote':
          children.push(createQuote(section.text || '', section.author || ''));
          break;
        case 'divider':
          children.push(createDivider());
          break;
        case 'ending':
          children.push(...createEnding(section.text || ''));
          break;
        default:
          if (section.text) {
            children.push(createParagraph(section.text));
          }
      }
    });
  }
  
  // 底部装饰线
  children.push(new Paragraph({
    spacing: { before: 400, after: 200 },
    border: {
      top: { color: COLORS.accent, space: 1, value: BorderStyle.SINGLE, size: 24 }
    },
    children: []
  }));
  
  // 构建文档
  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: "Microsoft YaHei", size: 22 }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          margin: { 
            top: convertInchesToTwip(1.2), 
            right: convertInchesToTwip(1.2), 
            bottom: convertInchesToTwip(1.2), 
            left: convertInchesToTwip(1.2) 
          }
        }
      },
      headers: {
        default: new Header({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 },
            border: {
              bottom: { color: COLORS.border, space: 1, value: BorderStyle.SINGLE, size: 4 }
            },
            children: [new TextRun({
              text: data.headerText || data.title.substring(0, 20),
              size: 16,
              color: COLORS.textLight,
              font: "Microsoft YaHei"
            })]
          })]
        })
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 200 },
            border: {
              top: { color: COLORS.border, space: 1, value: BorderStyle.SINGLE, size: 4 }
            },
            children: [
              new TextRun({ text: "— ", size: 18, color: COLORS.textLight, font: "Microsoft YaHei" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: COLORS.textLight, font: "Microsoft YaHei" }),
              new TextRun({ text: " —", size: 18, color: COLORS.textLight, font: "Microsoft YaHei" })
            ]
          })]
        })
      },
      children
    }]
  });
  
  return doc;
}

// 主函数
async function main() {
  const args = parseArgs();
  
  if (!args.input) {
    console.error('错误：请提供 --input=JSON文件路径');
    process.exit(1);
  }
  
  let data;
  try {
    const jsonContent = fs.readFileSync(args.input, 'utf-8');
    data = JSON.parse(jsonContent);
  } catch (err) {
    console.error('读取JSON文件失败:', err.message);
    process.exit(1);
  }
  
  const outputPath = args.output || path.join(
    process.env.USERPROFILE,
    '.qclaw', 'workspace', 'artifacts',
    `国乒_王楚钦我也不是多么有数_高级排版_${new Date().toISOString().slice(0, 10).replace(/-/g, '')}.docx`
  );
  
  const outputDir = path.dirname(outputPath);
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }
  
  try {
    const doc = buildDocument(data);
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
    console.log('✅ 高级排版文档已生成:', outputPath);
  } catch (err) {
    console.error('生成文档失败:', err.message);
    process.exit(1);
  }
}

function parseArgs() {
  const args = {};
  process.argv.slice(2).forEach(arg => {
    const [key, value] = arg.split('=');
    if (key && value) {
      args[key.replace(/^--/, '')] = value;
    }
  });
  return args;
}

main();
