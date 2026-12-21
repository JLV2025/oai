import type {
  PowerPointContext,
  PptTextShape,
  PresentationText,
} from '../shared/powerpoint.ts';
import { isRequirementSupported } from './host.ts';

/** 可能包含文本的形状类型（图片、线条、表格、图表等不读取文本，避免 textFrame 报错） */
const TEXT_SHAPE_TYPES = new Set(['TextBox', 'Placeholder', 'GeometricShape', 'Callout']);

/** 确认处于 PowerPoint 环境并检查所需 API 版本 */
function requirePowerPoint(): typeof PowerPoint {
  if (typeof PowerPoint === 'undefined') {
    throw new Error('当前不在 PowerPoint 环境中');
  }
  if (!isRequirementSupported('PowerPointApi', '1.5')) {
    throw new Error(
      '当前 PowerPoint 版本不支持所需接口（需要 PowerPointApi 1.5 及以上），请更新 Office 后重试。',
    );
  }
  return PowerPoint;
}

/**
 * 在当前 PowerPoint 请求上下文里定位用户正在编辑的幻灯片。
 * getSelectedSlides 返回的第一项是当前活动幻灯片（通常在左侧缩略图栏中被选中）。
 */
async function resolveActiveSlide(context: PowerPoint.RequestContext): Promise<{
  slide: PowerPoint.Slide;
  slideIndex: number;
  slideCount: number;
}> {
  const presentation = context.presentation;
  const slides = presentation.slides;
  slides.load('items/id');
  const selectedSlides = presentation.getSelectedSlides();
  selectedSlides.load('items/id');
  await context.sync();

  const active = selectedSlides.items[0];
  if (!active) {
    throw new Error('请先在左侧幻灯片列表中选中一张幻灯片');
  }
  const slideCount = slides.items.length;
  const found = slides.items.findIndex((slide) => slide.id === active.id);
  return { slide: active, slideIndex: found >= 0 ? found : 0, slideCount };
}

/**
 * 读取一组幻灯片的文本形状（非空文本）。
 * 先加载所有形状的 id/name/type，只对可能含文本的形状加载 textFrame/textRange/text；
 * 每读取一个形状时再单独容错，避免某个特殊形状导致整页读取失败。
 */
async function readSlidesTextShapes(
  context: PowerPoint.RequestContext,
  slides: PowerPoint.Slide[],
): Promise<PptTextShape[][]> {
  const result: PptTextShape[][] = slides.map(() => []);
  if (slides.length === 0) return result;

  for (const slide of slides) {
    slide.shapes.load('items/id,items/name,items/type');
  }
  await context.sync();

  interface Candidate {
    slidePos: number;
    shape: PowerPoint.Shape;
    shapeIndex: number;
    shapeId: string;
    name: string;
  }
  const candidates: Candidate[] = [];
  slides.forEach((slide, slidePos) => {
    slide.shapes.items.forEach((shape, shapeIndex) => {
      if (!TEXT_SHAPE_TYPES.has(String(shape.type ?? ''))) return;
      candidates.push({
        slidePos,
        shape,
        shapeIndex,
        shapeId: shape.id,
        name: shape.name ?? '',
      });
    });
  });
  if (candidates.length === 0) return result;

  for (const candidate of candidates) {
    candidate.shape.load('textFrame/textRange/text');
  }
  await context.sync();

  for (const candidate of candidates) {
    let text = '';
    try {
      text = candidate.shape.textFrame?.textRange?.text ?? '';
    } catch {
      // 不支持 TextFrame 的形状按无文本跳过
      text = '';
    }
    if (!text.trim()) continue;
    result[candidate.slidePos].push({
      shapeIndex: candidate.shapeIndex,
      shapeId: candidate.shapeId,
      name: candidate.name,
      text,
    });
  }
  return result;
}

/** 读取当前幻灯片上下文：页序号/总页数、所有非空文本形状、当前选中的形状 id */
export async function readPowerPointContext(): Promise<PowerPointContext> {
  const P = requirePowerPoint();
  return P.run(async (context) => {
    const { slide, slideIndex, slideCount } = await resolveActiveSlide(context);
    const selectedShapes = context.presentation.getSelectedShapes();
    selectedShapes.load('items/id');
    const perSlide = await readSlidesTextShapes(context, [slide]);
    await context.sync();
    return {
      slideIndex,
      slideCount,
      shapes: perSlide[0] ?? [],
      selectedShapeIds: selectedShapes.items.map((shape) => shape.id).filter(Boolean),
    };
  });
}

/** 读取整份演示文稿所有幻灯片的文本（用于「总结演示文稿」） */
export async function readPresentationText(): Promise<PresentationText> {
  const P = requirePowerPoint();
  return P.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load('items/id');
    await context.sync();
    const perSlide = await readSlidesTextShapes(context, slides.items);
    return {
      slideCount: slides.items.length,
      slides: slides.items.map((_, slideIndex) => ({
        slideIndex,
        shapes: perSlide[slideIndex] ?? [],
      })),
    };
  });
}

/**
 * 按形状 id 写回文本到当前活动幻灯片。
 * 写回前重新定位活动幻灯片；找不到对应形状（例如幻灯片已切换）时报错而不误改其他文本框。
 */
export async function writePowerPointShapeTexts(
  edits: Array<{ shapeId: string; text: string }>,
): Promise<void> {
  const P = requirePowerPoint();
  await P.run(async (context) => {
    const { slide } = await resolveActiveSlide(context);
    const shapes = slide.shapes;
    shapes.load('items/id');
    await context.sync();
    for (const edit of edits) {
      const index = shapes.items.findIndex((shape) => shape.id === edit.shapeId);
      if (index < 0) {
        throw new Error('找不到要修改的文本框（幻灯片内容可能已变化），请刷新后重试。');
      }
      const shape = shapes.items[index];
      shape.textFrame.textRange.text = edit.text;
    }
    await context.sync();
  });
}

/**
 * 在演示文稿末尾新建一页幻灯片，并添加标题与要点两个文本框。
 * 返回新幻灯片的页码（从 1 开始，等于新建后的总页数）。
 */
export async function addPowerPointSlide(title: string, bullets: string[]): Promise<number> {
  const P = requirePowerPoint();
  return P.run(async (context) => {
    const slides = context.presentation.slides;
    slides.add();
    await context.sync();
    const countResult = slides.getCount();
    await context.sync();
    const count = countResult.value;
    const slide = slides.getItemAt(count - 1);

    // 默认 16:9 幻灯片为 960×540 磅，文本框按该尺寸排版
    const titleBox = slide.shapes.addTextBox(title, { left: 40, top: 30, width: 880, height: 70 });
    titleBox.textFrame.textRange.font.size = 30;
    titleBox.textFrame.textRange.font.bold = true;

    const bodyText = bullets.map((bullet) => `• ${bullet}`).join('\n');
    const bodyBox = slide.shapes.addTextBox(bodyText, { left: 40, top: 120, width: 880, height: 380 });
    bodyBox.textFrame.textRange.font.size = 20;

    await context.sync();
    return count;
  });
}
