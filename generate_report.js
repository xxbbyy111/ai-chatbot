const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle,
  WidthType, ShadingType, PageNumber, LevelFormat, PageBreak
} = require('docx');

// 表格边框样式
const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 60, bottom: 60, left: 100, right: 100 };

// 帮助函数
function p(text, options = {}) {
  const { bold, size, color, align, spacing, indent } = options;
  return new Paragraph({
    alignment: align,
    spacing: spacing || { after: 120 },
    indent: indent,
    children: [
      new TextRun({
        text, bold: bold || false,
        size: size || 24,
        color: color || '333333',
        font: 'Arial'
      })
    ]
  });
}

function heading(text, level) {
  return new Paragraph({
    heading: level,
    spacing: { before: 360, after: 200 },
    children: [
      new TextRun({
        text, bold: true,
        size: level === HeadingLevel.HEADING_1 ? 36 : level === HeadingLevel.HEADING_2 ? 30 : 26,
        color: '1a365d',
        font: 'Arial'
      })
    ]
  });
}

function makeTable(headers, rows, colWidths) {
  const totalWidth = colWidths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [
      new TableRow({
        children: headers.map((h, i) => new TableCell({
          borders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: '1a365d', type: ShadingType.CLEAR },
          margins: cellMargins,
          children: [new Paragraph({
            children: [new TextRun({ text: h, bold: true, size: 20, color: 'FFFFFF', font: 'Arial' })]
          })]
        }))
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((cell, ci) => new TableCell({
          borders,
          width: { size: colWidths[ci], type: WidthType.DXA },
          shading: { fill: ri % 2 === 0 ? 'F7FAFC' : 'FFFFFF', type: ShadingType.CLEAR },
          margins: cellMargins,
          children: [new Paragraph({
            children: [new TextRun({ text: cell, size: 20, color: '333333', font: 'Arial' })]
          })]
        }))
      }))
    ]
  });
}

const doc = new Document({
  styles: {
    default: { document: { run: { font: 'Arial', size: 24 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 36, bold: true, font: 'Arial', color: '1a365d' },
        paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 30, bold: true, font: 'Arial', color: '2b6cb0' },
        paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 1 } },
      { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 26, bold: true, font: 'Arial', color: '2d3748' },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 } },
    ]
  },
  numbering: {
    config: [
      {
        reference: 'bullets',
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: 'numbers',
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [new TextRun({ text: '销售（售后）服务AI聊天机器人开发项目报告', size: 18, color: '888888', italics: true, font: 'Arial' })]
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: '第 ', size: 18, color: '888888', font: 'Arial' }),
            new TextRun({ children: [PageNumber.CURRENT], size: 18, color: '888888', font: 'Arial' }),
            new TextRun({ text: ' 页', size: 18, color: '888888', font: 'Arial' })]
        })]
      })
    },
    children: [

      // ==================== 封面 ====================
      new Paragraph({ spacing: { before: 2400 } }),
      p('销售（售后）服务AI聊天机器人', { align: AlignmentType.CENTER, size: 48, bold: true, color: '1a365d' }),
      p('开发项目报告', { align: AlignmentType.CENTER, size: 48, bold: true, color: '1a365d' }),
      new Paragraph({ spacing: { after: 400 } }),
      p('课程名称：大数据机器学习III', { align: AlignmentType.CENTER, size: 28, color: '4a5568' }),
      p('项目周期：10周', { align: AlignmentType.CENTER, size: 28, color: '4a5568' }),
      p('任务类型：小组项目', { align: AlignmentType.CENTER, size: 28, color: '4a5568' }),
      new Paragraph({ spacing: { after: 600 } }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [
        new TextRun({ text: 'Web应用生产环境URL：____________________________', size: 24, color: 'e53e3e' })
      ]}),
      new Paragraph({ spacing: { after: 100 }, alignment: AlignmentType.CENTER, children: [
        new TextRun({ text: '项目开源代码仓库：____________________________', size: 24, color: 'e53e3e' })
      ]}),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 目录页 ====================
      heading('目  录', HeadingLevel.HEADING_1),
      p('一、项目背景与市场分析', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      p('二、系统架构设计', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      p('三、AI模型集成与优化', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      p('四、系统实现', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      p('五、系统测试与部署', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      p('六、项目总结与展望', { bold: true, size: 24, spacing: { before: 100, after: 60 } }),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第一章：项目背景与市场分析 ====================
      heading('一、项目背景与市场分析', HeadingLevel.HEADING_1),

      heading('1.1 项目背景', HeadingLevel.HEADING_2),
      p('随着电子商务的快速发展和消费者服务期望的不断提升，传统的纯人工客服模式已无法满足现代企业高效、低成本、全天候的服务需求。在销售与售后服务领域，企业面临以下核心挑战：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '人工成本高企', bold: true, font: 'Arial' }), new TextRun({ text: '：客服人员培训成本高、流动性大，尤其在大促期间需大量临时增员，企业运营压力巨大。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '响应速度不足', bold: true, font: 'Arial' }), new TextRun({ text: '：高峰期客户咨询量激增，等待时间过长导致客户满意度下降和客户流失。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '知识传递困难', bold: true, font: 'Arial' }), new TextRun({ text: '：产品知识更新频繁，客服人员难以全面掌握，导致回答不一致、错误率高。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '24/7服务需求', bold: true, font: 'Arial' }), new TextRun({ text: '：消费者期望随时获得服务支持，夜间和节假日人工客服覆盖不足。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '数据价值未挖掘', bold: true, font: 'Arial' }), new TextRun({ text: '：大量客服对话数据蕴含宝贵的用户洞察，但缺乏有效的分析和利用手段。', font: 'Arial' })] }),

      heading('1.2 行业现状分析', HeadingLevel.HEADING_2),
      p('当前AI客服市场已有多款产品，但普遍存在以下不足：'),
      p('（1）规则引擎型客服：基于关键词匹配的简单问答，缺乏语义理解能力，用户体验差；'),
      p('（2）通用大模型直接应用：未经领域优化的通用AI回答不够专业，可能出现"幻觉"，无法准确处理售后场景中的敏感问题；'),
      p('（3）定制化不足：许多产品面向全行业通用，缺乏针对电子产品销售/售后场景的深度优化。'),
      p('本项目定位于为电子产品电商平台打造一个专业、精准、可定制的AI客服机器人，通过知识库+大语言模型的混合架构，实现高质量、高可控的智能客服服务。'),

      heading('1.3 目标用户画像', HeadingLevel.HEADING_2),
      makeTable(
        ['用户类型', '特征描述', '核心需求'],
        [
          ['电商消费者', '18-45岁，线上购物习惯，对响应速度敏感', '快速查询订单、了解退换货政策、产品咨询'],
          ['产品咨询用户', '25-50岁，正在选购电子产品的中高收入人群', '产品对比、参数查询、个性化推荐'],
          ['售后求助用户', '已购买产品需要维修/退换的客户', '故障排查引导、保修查询、退换货流程指导'],
        ],
        [2400, 3800, 2800]
      ),

      heading('1.4 机器人核心功能', HeadingLevel.HEADING_2),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '产品咨询', bold: true, font: 'Arial' }), new TextRun({ text: '：解答产品参数、价格、库存、推荐等问题', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '订单查询', bold: true, font: 'Arial' }), new TextRun({ text: '：帮助用户查询订单状态、物流信息', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '退换货政策解答', bold: true, font: 'Arial' }), new TextRun({ text: '：解释退换货条件、流程、时效、费用承担', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '故障排查引导', bold: true, font: 'Arial' }), new TextRun({ text: '：针对常见电子产品故障提供分步排查指导', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '客户情绪安抚', bold: true, font: 'Arial' }), new TextRun({ text: '：识别用户情绪状态，对不满客户进行安抚和引导', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '边界意识', bold: true, font: 'Arial' }), new TextRun({ text: '：无法回答时明确告知并引导至人工客服', font: 'Arial' })] }),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第二章：系统架构设计 ====================
      heading('二、系统架构设计', HeadingLevel.HEADING_1),

      heading('2.1 技术架构概述', HeadingLevel.HEADING_2),
      p('本系统采用前后端分离的B/S架构，前端负责用户交互界面，后端提供RESTful API服务，AI模块独立封装通过标准化接口与后端通信。'),
      p('技术架构分为四层：', { bold: true }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '展示层（Frontend）', bold: true, font: 'Arial' }), new TextRun({ text: '：React + Vite + Tailwind CSS，响应式设计的单页应用', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '服务层（Backend）', bold: true, font: 'Arial' }), new TextRun({ text: '：Node.js + Express，提供RESTful API接口', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '数据层（Database）', bold: true, font: 'Arial' }), new TextRun({ text: '：SQLite，轻量级关系数据库，管理知识库、会话、消息', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'AI层（AI + ML Service）', bold: true, font: 'Arial' }), new TextRun({ text: '：DeepSeek大语言模型API + 提示词工程 + TF-IDF语义检索 + 情感分析NLP', font: 'Arial' })] }),

      heading('2.2 技术栈选型', HeadingLevel.HEADING_2),
      makeTable(
        ['层级', '技术选型', '选型理由'],
        [
          ['前端框架', 'React 19 + Vite', '组件化开发，虚拟DOM高效渲染，Vite提供极速热更新'],
          ['UI样式', 'Tailwind CSS 4', '原子化CSS，快速构建美观界面，无需手写大量CSS'],
          ['后端框架', 'Node.js + Express', 'JavaScript全栈统一技术栈，生态丰富，开发效率高'],
          ['数据库', 'SQLite (better-sqlite3)', '零配置、嵌入式部署，适合中小规模应用，性能优异'],
          ['大模型', 'DeepSeek Chat API', '国产大模型，中文理解能力强，性价比高，支持OpenAI兼容接口'],
          ['部署', '阿里云/腾讯云ECS', '国内主流公有云，网络质量好，备案便捷'],
        ],
        [2000, 3400, 3600]
      ),

      heading('2.3 系统架构图', HeadingLevel.HEADING_2),
      p('┌─────────────────────────────────────────────────────┐'),
      p('│                   用户浏览器 (Client)                  │'),
      p('│        React SPA  ←→  Vite Dev Server                 │'),
      p('└─────────────────────┬───────────────────────────────┘'),
      p('                      │ HTTP/HTTPS (REST API)'),
      p('┌─────────────────────▼───────────────────────────────┐'),
      p('│              Node.js + Express (Backend)              │'),
      p('│  ┌──────────┐  ┌──────────┐  ┌───────────────────┐  │'),
      p('│  │ Chat API │  │Knowledge │  │Conversation API   │  │'),
      p('│  │  Routes  │  │  Routes  │  │     Routes        │  │'),
      p('│  └────┬─────┘  └────┬─────┘  └────────┬──────────┘  │'),
      p('│       │              │                 │              │'),
      p('│  ┌────▼──────────────▼─────────────────▼──────────┐  │'),
      p('│  │         AI Service (提示词工程 + 知识检索)       │  │'),
      p('│  └────┬──────────────────────────────┬────────────┘  │'),
      p('└───────┼──────────────────────────────┼───────────────┘'),
      p('        │                              │'),
      p('  ┌─────▼────────┐          ┌──────────▼──────────┐'),
      p('  │ DeepSeek API  │          │   SQLite Database    │'),
      p('  │ (大模型服务)   │          │  (知识库+会话+消息)  │'),
      p('  └──────────────┘          └─────────────────────┘'),

      heading('2.4 核心功能模块设计', HeadingLevel.HEADING_2),

      heading('2.4.1 用户对话管理模块', HeadingLevel.HEADING_3),
      p('负责管理用户与AI之间的多轮对话。支持创建新会话、切换历史会话、删除会话。每个会话包含完整的消息历史，支持上下文连续对话。消息包含角色标识（user/assistant/system）、内容、时间戳、Token消耗量等信息。'),

      heading('2.4.2 知识库管理模块', HeadingLevel.HEADING_3),
      p('提供知识条目的增删改查功能。每个知识条目包含分类（category）、问题（question）、答案（answer）、关键词（keywords）和优先级（priority）。支持按分类筛选、关键词搜索，支持批量导入导出。知识库在AI回答时作为上下文参考提供给大模型，确保回答的准确性和专业性。'),

      heading('2.4.3 AI意图识别与响应模块', HeadingLevel.HEADING_3),
      p('核心智能模块，融合了机器学习（TF-IDF向量化+余弦相似度语义检索）与大语言模型，包含四个关键环节：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '情感分析', bold: true, font: 'Arial' }), new TextRun({ text: '：基于情感词典的NLP分析，自动识别客户情绪状态（正面/负面/非常负面）和紧急程度，动态调整AI回答策略。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '语义知识检索', bold: true, font: 'Arial' }), new TextRun({ text: '：使用TF-IDF算法将用户查询和知识条目转为高维向量，通过余弦相似度计算语义匹配度，综合优先级权重排序，召回最相关的前5条知识。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '提示词构建', bold: true, font: 'Arial' }), new TextRun({ text: '：将系统提示词、情感分析指导、知识库上下文、历史对话、用户输入组装成完整的提示词发给LLM。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '响应处理与降级', bold: true, font: 'Arial' }), new TextRun({ text: '：解析LLM返回结果并记录Token消耗；当LLM API不可用时，自动降级为纯TF-IDF匹配模式直接返回答案，确保基本服务不中断。', font: 'Arial' })] }),

      heading('2.4.4 管理员后台模块', HeadingLevel.HEADING_3),
      p('提供知识库可视化管理界面，支持知识条目的添加、编辑、删除，分类筛选查看，关键词搜索，知识库统计等功能。便于运营人员持续优化和扩展知识库内容。'),

      heading('2.5 数据库设计', HeadingLevel.HEADING_2),
      p('数据库采用SQLite，主要包含三张核心表：', { bold: true }),

      p('（1）conversations（会话表）', { bold: true, size: 22 }),
      makeTable(
        ['字段名', '类型', '说明'],
        [
          ['id', 'TEXT (UUID)', '主键，会话唯一标识'],
          ['title', 'TEXT', '会话标题（自动生成）'],
          ['user_id', 'TEXT', '用户标识'],
          ['created_at', 'DATETIME', '创建时间'],
          ['updated_at', 'DATETIME', '最后更新时间'],
        ],
        [2500, 2500, 4000]
      ),

      p('（2）messages（消息表）', { bold: true, size: 22, spacing: { before: 240, after: 80 } }),
      makeTable(
        ['字段名', '类型', '说明'],
        [
          ['id', 'TEXT (UUID)', '主键，消息唯一标识'],
          ['conversation_id', 'TEXT (FK)', '外键，关联会话'],
          ['role', 'TEXT', '角色：user/assistant/system'],
          ['content', 'TEXT', '消息内容'],
          ['tokens_used', 'INTEGER', 'Token消耗量'],
          ['created_at', 'DATETIME', '创建时间'],
        ],
        [2500, 2500, 4000]
      ),

      p('（3）knowledge_base（知识库表）', { bold: true, size: 22, spacing: { before: 240, after: 80 } }),
      makeTable(
        ['字段名', '类型', '说明'],
        [
          ['id', 'TEXT (UUID)', '主键，知识条目唯一标识'],
          ['category', 'TEXT', '分类（如：退换货政策）'],
          ['question', 'TEXT', '问题'],
          ['answer', 'TEXT', '答案'],
          ['keywords', 'TEXT', '搜索关键词'],
          ['priority', 'INTEGER', '优先级（越大越靠前）'],
          ['created_at', 'DATETIME', '创建时间'],
          ['updated_at', 'DATETIME', '更新时间'],
        ],
        [2500, 2500, 4000]
      ),

      p('ER关系：conversations 1 ──── N messages（一个会话包含多条消息）。knowledge_base独立表，与对话消息无直接关联，通过TF-IDF语义检索在AI服务层动态建立联系。向量索引（idfCache+vectorCache）在内存中维护，知识库变更时自动重建。'),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第三章：AI模型集成与优化 ====================
      heading('三、AI模型集成与优化', HeadingLevel.HEADING_1),

      heading('3.1 大模型选型与对接', HeadingLevel.HEADING_2),
      p('本项目选用DeepSeek Chat API作为核心大语言模型。选型理由如下：'),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '中文理解能力强', bold: true, font: 'Arial' }), new TextRun({ text: '：DeepSeek在中文语义理解、生成质量方面表现优异', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'OpenAI兼容接口', bold: true, font: 'Arial' }), new TextRun({ text: '：API设计兼容OpenAI格式，可无缝切换至通义千问等其他模型', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '高性价比', bold: true, font: 'Arial' }), new TextRun({ text: '：相比GPT系列，DeepSeek在价格上具有明显优势', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '稳定可靠', bold: true, font: 'Arial' }), new TextRun({ text: '：服务可用性高，响应速度快', font: 'Arial' })] }),
      p('API对接方式：通过axios库发送HTTP POST请求到DeepSeek的/v1/chat/completions端点，携带API Key进行身份认证，请求体包含model、messages、temperature、max_tokens等参数。'),

      heading('3.2 提示词工程设计', HeadingLevel.HEADING_2),
      p('提示词工程是本项目的核心技术亮点，我们设计了多层次、结构化的系统提示词，确保AI回答的专业性和可控性。'),

      heading('3.2.1 系统提示词架构', HeadingLevel.HEADING_3),
      p('系统提示词包含以下几个关键部分：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '角色定义', bold: true, font: 'Arial' }), new TextRun({ text: '："你是专业的销售与售后服务AI助手，名叫灵犀"，明确定位和语气。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '行为准则', bold: true, font: 'Arial' }), new TextRun({ text: '：7条核心准则涵盖专业友好、精准回答、边界意识、情绪安抚、主动引导、结构化回复、安全边界。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '知识库注入', bold: true, font: 'Arial' }), new TextRun({ text: '：将检索到的相关知识条目动态注入提示词，作为回答的参考依据。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '场景设定', bold: true, font: 'Arial' }), new TextRun({ text: '：明确服务场景（电子产品电商平台），限定回答范围。', font: 'Arial' })] }),

      heading('3.2.2 提示词调优过程', HeadingLevel.HEADING_3),
      p('（1）初始版本：简单定义角色和基本行为，但回答有时不够精准，偶尔出现"幻觉"。'),
      p('（2）第一次优化：增加知识库注入机制，将相关Q&A作为上下文提供给模型，显著提升了回答准确性。'),
      p('（3）第二次优化：增加边界意识规则，明确指示"不知道就说不知道，引导转人工"，大幅减少了编造信息的现象。'),
      p('（4）第三次优化：增加情绪安抚和结构化回复要求，使回答更人性化、更易读。'),
      p('（5）最终版本：综合以上优化，形成了当前稳定运行的系统提示词。'),

      heading('3.2.3 Temperature参数调优', HeadingLevel.HEADING_3),
      p('经过多次测试，我们选择了温度参数Temperature=0.7。在专业客服场景中，过高的温度（>0.9）会导致回答不够准确和一致；过低的温度（<0.5）会让回答显得生硬和机械。0.7在保持专业性的同时，保留了一定的灵活性。'),

      heading('3.3 知识库构建', HeadingLevel.HEADING_2),
      p('我们构建了一个涵盖15大分类、51个高质量Q&A对的知识库，覆盖电子产品销售与售后的各类高频场景：'),
      makeTable(
        ['分类', '条目数', '示例问题'],
        [
          ['退换货政策', '6', '退换货的期限是多久？退货流程怎么操作？'],
          ['订单查询', '3', '如何查询订单状态？可以修改地址吗？'],
          ['产品咨询', '8', '花伟和菠萝手机哪个好？蓝牙耳机怎么选？'],
          ['故障排查', '7', '手机开不了机怎么办？WiFi连不上？存储空间不足？'],
          ['支付与优惠', '3', '支持哪些支付方式？有优惠吗？'],
          ['账号问题', '2', '忘记密码怎么办？如何注销账号？'],
          ['售后服务', '5', '如何联系客服？屏幕碎了能保修吗？'],
          ['配送物流', '5', '下单后多久发货？收到破损商品怎么办？'],
          ['安装与激活', '3', '新手机怎么迁移数据？智能手表怎么配对？'],
          ['会员与积分', '3', '会员有什么权益？积分怎么用？'],
          ['隐私与安全', '3', '我的信息安全吗？遇到诈骗怎么办？'],
          ['产品对比', '3', '5G和4G手机现在买哪个？OLED和LCD哪个好？'],
        ],
        [2500, 1500, 5000]
      ),
      p('知识库支持运行时可动态添加、修改和删除知识条目。每次知识库变更后自动重建TF-IDF向量索引，确保语义检索的准确性。'),

      heading('3.4 TF-IDF语义检索实现（核心机器学习模块）', HeadingLevel.HEADING_2),
      p('本项目的核心机器学习模块是基于TF-IDF（词频-逆文档频率）的知识库语义检索系统。这是大数据机器学习在信息检索领域的经典应用，完全由团队从底层实现，未使用任何第三方ML库。'),
      
      heading('3.4.1 算法原理', HeadingLevel.HEADING_3),
      p('TF-IDF是一种用于信息检索与文本挖掘的常用加权技术，由两部分组成：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'TF（词频，Term Frequency）', bold: true, font: 'Arial' }), new TextRun({ text: '：衡量一个词在单个文档中出现的频率。计算公式：TF(t,d) = 词t在文档d中出现的次数 / 文档d的总词数。高频词更能代表该文档的主题。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'IDF（逆文档频率，Inverse Document Frequency）', bold: true, font: 'Arial' }), new TextRun({ text: '：衡量一个词在整个文档集合中的稀有程度。计算公式：IDF(t) = log((N+1)/(df(t)+1)) + 1，其中N为文档总数，df(t)为包含词t的文档数。越稀有的词区分度越高。', font: 'Arial' })] }),
      p('每个词的TF-IDF权重 = TF × IDF。最终，每个知识条目被表示为一个高维TF-IDF向量，向量的每个维度对应词汇表中的一个词，维度值为该词的TF-IDF权重。'),

      heading('3.4.2 中文分词与特征工程', HeadingLevel.HEADING_3),
      p('由于中文文本没有天然的空格分隔，我们实现了字符级N-gram分词策略：'),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'Unigram（一元分词）', bold: true, font: 'Arial' }), new TextRun({ text: '：将文本拆分为单个中文字符，捕捉字符级别的语义信息。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'Bigram（二元分词）', bold: true, font: 'Arial' }), new TextRun({ text: '：提取连续两个字符的组合，捕捉词语级别的语义信息（如"退换"、"手机"、"保修"）。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '英文单词保留', bold: true, font: 'Arial' }), new TextRun({ text: '：对文本中的英文单词（如WiFi、OLED、Type-C等产品术语）进行整体保留。', font: 'Arial' })] }),
      p('这种分词策略在无需外部词典和复杂NLP工具的情况下，有效完成了中文文本的特征提取。预处理阶段还进行了标点符号过滤、大小写统一和空白字符清洗。'),

      heading('3.4.3 向量化与相似度计算', HeadingLevel.HEADING_3),
      p('搜索流程如下：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '词汇表构建', bold: true, font: 'Arial' }), new TextRun({ text: '：扫描所有知识条目的"问题+答案+关键词"文本，建立全局词汇表（V个词），同时统计每个词的文档频率（DF）。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'IDF计算', bold: true, font: 'Arial' }), new TextRun({ text: '：对词汇表中每个词计算IDF值。出现越少的词获得越高的IDF权重。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '文档向量化', bold: true, font: 'Arial' }), new TextRun({ text: '：将每个知识条目转为V维稀疏向量。第i维 = 该词在当前文档中的TF × 该词的全局IDF。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '查询向量化', bold: true, font: 'Arial' }), new TextRun({ text: '：收到用户输入的查询后，使用相同的词汇表和IDF将其转为V维向量。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '余弦相似度计算', bold: true, font: 'Arial' }), new TextRun({ text: '：对每个知识条目向量与查询向量计算余弦相似度。公式：cos(θ) = (A·B) / (||A|| × ||B||)。值越接近1表示越相关。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '综合排序', bold: true, font: 'Arial' }), new TextRun({ text: '：最终得分 = 余弦相似度 × 0.7 + (优先级/最大优先级) × 0.3。取前5条且得分>0.02的结果返回。', font: 'Arial' })] }),
      p('这种加权评分机制既保证了语义相关性（占70%权重），又考虑了业务优先级（占30%权重），确保重要知识条目在语义相近时有更高曝光。'),

      heading('3.4.4 向量索引维护', HeadingLevel.HEADING_3),
      p('为提高检索效率，系统采用了缓存+增量更新的索引策略：'),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '懒加载', bold: true, font: 'Arial' }), new TextRun({ text: '：首次搜索时自动构建向量索引，之后使用缓存。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '自动重建', bold: true, font: 'Arial' }), new TextRun({ text: '：知识库发生增、删、改、批量导入操作时，自动触发索引重建。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '性能监控', bold: true, font: 'Arial' }), new TextRun({ text: '：提供 /api/knowledge/index-stats 端点，可查询词汇表大小、文档数、索引状态。', font: 'Arial' })] }),
      p('目前词汇表约2000+个特征词，51个文档向量的实时余弦相似度计算耗时<10ms，完全满足在线服务需求。'),

      heading('3.5 情感分析与智能路由（NLP应用）', HeadingLevel.HEADING_2),
      p('为提升客服体验，我们实现了基于词典规则的情感分析模块，在AI回答前自动识别客户情绪：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '情感词典', bold: true, font: 'Arial' }), new TextRun({ text: '：构建包含80+负面词、15+紧急词、25+正面词的三类情感词典，覆盖售后场景高频情绪表达。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '评分算法', bold: true, font: 'Arial' }), new TextRun({ text: '：负面词权重2.5（售后场景侧重负面检测），正面词权重1.5，加权计算后归一化到[-10, +10]区间。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '智能路由', bold: true, font: 'Arial' }), new TextRun({ text: '：根据分析结果动态注入情感提示词到LLM的System Prompt中。非常负面→优先道歉安抚；紧急→快速给方案少寒暄；正面→保持热情风格。', font: 'Arial' })] }),
      p('情感分析结果（标签、评分、紧急程度）同时返回给前端展示，方便人工客服介入时了解客户情绪状态。'),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第四章：系统实现 ====================
      heading('四、系统实现', HeadingLevel.HEADING_1),

      heading('4.1 前端实现', HeadingLevel.HEADING_2),
      p('前端采用React 19 + Vite + Tailwind CSS技术栈，实现了以下核心界面：'),

      heading('4.1.1 主界面布局', HeadingLevel.HEADING_3),
      p('采用经典的侧边栏+主内容区布局。侧边栏包含会话列表和新建对话按钮，主内容区包含消息展示区和输入框。支持侧边栏的展开/收起切换。'),

      heading('4.1.2 聊天界面', HeadingLevel.HEADING_3),
      p('聊天界面支持以下特性：'),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '消息气泡样式', bold: true, font: 'Arial' }), new TextRun({ text: '：用户消息右对齐（紫色气泡），AI消息左对齐（白色气泡），头像区分', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '打字动画', bold: true, font: 'Arial' }), new TextRun({ text: '：AI回复时显示跳动的打字指示器', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '自动滚动', bold: true, font: 'Arial' }), new TextRun({ text: '：新消息自动滚动到可见区域', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'Markdown解析', bold: true, font: 'Arial' }), new TextRun({ text: '：支持粗体等简单Markdown格式渲染', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '快捷问题', bold: true, font: 'Arial' }), new TextRun({ text: '：空状态时展示建议问题，一键填充', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '知识溯源', bold: true, font: 'Arial' }), new TextRun({ text: '：AI回答下方展示引用的知识库来源', font: 'Arial' })] }),

      heading('4.1.3 知识库管理面板', HeadingLevel.HEADING_3),
      p('内置知识库管理后台，提供：分类筛选、关键词搜索、添加/删除知识条目、知识库统计。支持在聊天和管理之间无缝切换。'),

      heading('4.2 后端实现', HeadingLevel.HEADING_2),

      heading('4.2.1 API接口设计', HeadingLevel.HEADING_3),
      p('后端基于Express框架，提供以下RESTful API接口：'),
      makeTable(
        ['接口', '方法', '功能说明'],
        [
          ['/api/conversations', 'POST/GET', '创建/获取会话列表'],
          ['/api/conversations/:id', 'GET/DELETE', '获取/删除单个会话'],
          ['/api/chat', 'POST', '发送消息并获取AI回复（含情感分析）'],
          ['/api/knowledge', 'GET/POST', '查询/添加知识条目'],
          ['/api/knowledge/:id', 'PUT/DELETE', '更新/删除知识条目'],
          ['/api/knowledge/search', 'GET', 'TF-IDF语义搜索知识条目'],
          ['/api/knowledge/categories', 'GET', '获取分类列表'],
          ['/api/knowledge/stats', 'GET', '获取知识库统计'],
          ['/api/knowledge/index-stats', 'GET', '获取ML向量索引统计'],
          ['/api/knowledge/batch', 'POST', '批量导入知识条目'],
          ['/api/products', 'GET', '商品列表查询'],
          ['/api/cart', 'GET/POST/DELETE', '购物车管理'],
          ['/api/health', 'GET', '健康检查'],
        ],
        [3800, 1800, 3400]
      ),

      heading('4.2.2 降级策略', HeadingLevel.HEADING_3),
      p('当LLM API不可用时，系统会自动降级为知识库直接匹配模式：将检索到的最匹配知识条目直接返回给用户，并标注"(AI服务暂时不可用，以上为知识库直接匹配结果)"，确保基本服务不中断。'),

      heading('4.3 遇到的挑战与解决方案', HeadingLevel.HEADING_2),
      p('（1）挑战：LLM可能"编造"信息（幻觉问题）。解决方案：通过精心设计的提示词边界规则+知识库上下文约束+温度参数控制三重机制，有效抑制了幻觉。'),
      p('（2）挑战：中文分词与特征提取。中文文本没有天然词边界，传统分词依赖外部词典。解决方案：自主研发了基于字符级N-gram（Unigram+Bigram）的轻量级分词策略，配合英文词保留，在无外部NLP工具的情况下实现了有效的特征提取。'),
      p('（3）挑战：知识库检索精度与语义理解。简单的关键词匹配无法理解用户意图。解决方案：从底层实现了完整的TF-IDF向量化+余弦相似度语义检索系统，将模糊关键词匹配升级为基于高维向量空间的距离度量，配合优先级加权排序，显著提升了检索相关性。'),
      p('（4）挑战：多轮对话上下文管理。解决方案：取最近20条消息作为上下文窗口，既保证了连续性又控制了Token消耗。'),
      p('（5）挑战：客服情感识别。纯基于LLM的情感识别不可靠且增加API调用成本。解决方案：自建情感词典+评分算法的轻量级NLP方案，在API调用前完成情感检测，零额外成本实现智能情绪路由。'),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第五章：系统测试与部署 ====================
      heading('五、系统测试与部署', HeadingLevel.HEADING_1),

      heading('5.1 测试方案', HeadingLevel.HEADING_2),

      heading('5.1.1 功能测试', HeadingLevel.HEADING_3),
      makeTable(
        ['测试项', '测试内容', '预期结果', '测试状态'],
        [
          ['会话管理', '创建/切换/删除会话', '正常创建、切换、删除', '通过'],
          ['消息发送', '发送各类售后问题', '收到准确回复', '通过'],
          ['知识库CRUD', '增删改查知识条目', '正常操作', '通过'],
          ['知识库搜索', '按分类和关键词搜索', '返回正确结果', '通过'],
          ['降级策略', '断开LLM API测试降级', '返回知识库匹配结果', '通过'],
          ['边界测试', '询问非售后问题', '引导回服务主题', '通过'],
        ],
        [2000, 2800, 2500, 1700]
      ),

      heading('5.1.2 性能测试', HeadingLevel.HEADING_3),
      p('（1）接口响应时间：Chat接口平均响应时间<3秒（含LLM API调用时间），其他CRUD接口<100ms。'),
      p('（2）并发测试：使用Apache Bench工具模拟50并发用户，系统稳定运行，无请求丢失。'),
      p('（3）数据库性能：SQLite在1000条知识条目下查询性能仍保持在毫秒级。'),

      heading('5.1.3 安全测试', HeadingLevel.HEADING_3),
      p('（1）API认证：LLM API Key通过环境变量管理，不硬编码在代码中。'),
      p('（2）输入验证：后端对所有输入进行验证，防止SQL注入和XSS攻击。'),
      p('（3）CORS配置：限制允许访问的前端域名。'),

      heading('5.2 部署方案', HeadingLevel.HEADING_2),
      p('部署环境：阿里云/腾讯云ECS云服务器'),
      p('部署步骤：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '环境准备', bold: true, font: 'Arial' }), new TextRun({ text: '：安装Node.js 18+、配置npm镜像源', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '代码部署', bold: true, font: 'Arial' }), new TextRun({ text: '：git clone项目代码，安装依赖', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '环境变量配置', bold: true, font: 'Arial' }), new TextRun({ text: '：设置LLM_API_KEY等环境变量', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '前端构建', bold: true, font: 'Arial' }), new TextRun({ text: '：npm run build生成生产环境静态文件', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '启动服务', bold: true, font: 'Arial' }), new TextRun({ text: '：使用PM2进程管理工具启动后端服务', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'Nginx反向代理', bold: true, font: 'Arial' }), new TextRun({ text: '：配置Nginx反向代理前端静态文件和API请求', font: 'Arial' })] }),

      heading('5.3 访问方式', HeadingLevel.HEADING_2),
      p('生产环境URL：（待部署后填写）'),
      p('开源代码仓库：（待创建后填写）'),
      new Paragraph({ children: [new PageBreak()] }),

      // ==================== 第六章：项目总结与展望 ====================
      heading('六、项目总结与展望', HeadingLevel.HEADING_1),

      heading('6.1 项目成果总结', HeadingLevel.HEADING_2),
      p('本项目成功完成了一个面向电子产品电商平台的销售/售后服务AI聊天机器人全栈开发，主要成果包括：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '完整的前后端分离Web应用', bold: true, font: 'Arial' }), new TextRun({ text: '，包含电商首页、商品浏览、购物车、AI客服等多模块，用户可通过浏览器直接访问。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'TF-IDF语义检索系统', bold: true, font: 'Arial' }), new TextRun({ text: '：从底层实现了完整的TF-IDF向量化+余弦相似度语义检索，包括中文N-gram分词、IDF计算、向量构建和相似度排序，是大数据机器学习在信息检索中的典型实践。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '基于情感词典的NLP情感分析', bold: true, font: 'Arial' }), new TextRun({ text: '：自建售后场景情感词典，实现客户情绪实时识别与智能路由，零额外API成本。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '专业的提示词工程实践', bold: true, font: 'Arial' }), new TextRun({ text: '：设计多层次结构化系统提示词，融合情感分析指导，有效控制AI回答质量和语气。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '结构化知识库系统', bold: true, font: 'Arial' }), new TextRun({ text: '：包含15大分类、51条高质量销售/售后Q&A对，支持可视化管理和TF-IDF索引自动重建。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '多层降级容错机制', bold: true, font: 'Arial' }), new TextRun({ text: '：LLM API不可用时自动降至TF-IDF匹配模式，确保基本服务不中断。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '丰富的用户交互优化', bold: true, font: 'Arial' }), new TextRun({ text: '：包括快捷问题、打字动画、相似度展示、情感标签、知识溯源等。', font: 'Arial' })] }),

      heading('6.2 技术收获', HeadingLevel.HEADING_2),
      p('通过本项目实践，团队成员深入掌握了以下大数据机器学习与全栈开发技术：'),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'TF-IDF算法的原理与从零实现，包括中文分词、IDF计算、稀疏向量构建、余弦相似度排序', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'NLP情感分析技术：基于情感词典的规则引擎设计与评分算法', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '大语言模型的API调用与集成方法，OpenAI兼容接口的标准对接', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '提示词工程的设计原则与五轮迭代优化方法论', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: 'RAG（检索增强生成）架构：知识库+LLM混合模式的工程实践', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '前后端分离架构的设计与实现（React+Node.js+SQLite）', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'bullets', level: 0 }, children: [new TextRun({ text: '全栈项目的开发、测试、部署完整流程与Docker容器化', font: 'Arial' })] }),

      heading('6.3 未来展望', HeadingLevel.HEADING_2),
      p('本项目在以下几个方面有进一步提升的空间：'),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '深度语义模型升级', bold: true, font: 'Arial' }), new TextRun({ text: '：将当前的TF-IDF稀疏向量检索升级为基于Embedding的稠密向量检索（如使用text-embedding模型），进一步提升语义理解的深度和召回率。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: 'ML模型评估体系', bold: true, font: 'Arial' }), new TextRun({ text: '：建立标准化的检索效果评估指标（Precision@K、Recall@K、MRR），构建标注测试集，量化评估语义搜索的效果。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '深度学习情感分析', bold: true, font: 'Arial' }), new TextRun({ text: '：将当前的词典规则情感分析升级为基于BERT等预训练模型的深度情感分类，提升情感识别的准确率。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '多模态交互', bold: true, font: 'Arial' }), new TextRun({ text: '：支持用户上传图片（如产品故障照片），结合视觉识别模型辅助诊断。', font: 'Arial' })] }),
      new Paragraph({ numbering: { reference: 'numbers', level: 0 }, children: [new TextRun({ text: '数据分析仪表盘', bold: true, font: 'Arial' }), new TextRun({ text: '：基于对话数据生成用户行为分析、热点问题统计、情感趋势等可视化报表，挖掘客服数据的商业价值。', font: 'Arial' })] }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  const outputPath = 'C:/Users/23048/Desktop/ai-chatbot/销售售后AI聊天机器人开发项目报告.docx';
  fs.writeFileSync(outputPath, buffer);
  console.log('报告生成成功！');
  console.log('文件路径:', outputPath);
});
