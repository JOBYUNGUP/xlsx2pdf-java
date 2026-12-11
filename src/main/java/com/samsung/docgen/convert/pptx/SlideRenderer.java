package com.samsung.docgen.convert.pptx;

import java.awt.AlphaComposite;
import java.awt.Composite;
import java.awt.Dimension;
import java.awt.Font;
import java.awt.FontFormatException;
import java.awt.Graphics2D;
import java.awt.GraphicsEnvironment;
import java.awt.Insets;
import java.awt.Paint;
import java.awt.RenderingHints;
import java.awt.Shape;
import java.awt.Stroke;
import java.awt.font.TextLayout;
import java.awt.geom.AffineTransform;
import java.awt.geom.Dimension2D;
import java.awt.geom.Rectangle2D;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Path;
import java.text.AttributedString;
import java.util.HashSet;
import java.util.Iterator;
import java.util.Locale;
import java.util.Set;
import java.util.concurrent.Callable;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;
import java.util.concurrent.ThreadFactory;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.TimeoutException;

import javax.imageio.ImageIO;
import javax.imageio.ImageReader;
import javax.imageio.stream.ImageInputStream;

import org.apache.poi.common.usermodel.fonts.FontInfo;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.sl.draw.DrawFactory;
import org.apache.poi.sl.draw.DrawFontManager;
import org.apache.poi.sl.draw.DrawFontManagerDefault;
import org.apache.poi.sl.draw.DrawTextFragment;
import org.apache.poi.sl.draw.Drawable;
import org.apache.poi.sl.draw.ImageRenderer;
import org.apache.poi.sl.usermodel.GraphicalFrame;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFGraphicFrame;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import com.samsung.docgen.convert.xlsx.ChartPainter;
import com.samsung.docgen.convert.xlsx.Context;
import com.samsung.docgen.core.ConversionLimitException;
import com.samsung.docgen.core.ConversionOptions;
import com.samsung.docgen.core.ConversionReport;
import com.samsung.docgen.render.pdf.DocFonts;
import com.samsung.docgen.render.pdf.GraphicsCanvas;
import com.samsung.docgen.render.pdf.VectorGraphics2D;
import com.samsung.docgen.core.XlsxSecurityException;
import com.samsung.docgen.convert.xlsx.XlsxToPdfConverter;
import com.samsung.docgen.render.pdf.Colors;
import com.samsung.docgen.template.FieldLocator;
import com.samsung.docgen.render.pdf.FontRegistry;
import com.samsung.docgen.render.pdf.VectorImages;

/**
 * pptx 슬라이드를 Graphics2D(PDF·SVG)에 그립니다. 슬라이드 모델과 도형·글자 배치는 POI(XSLF)를 쓰고,
 * 글꼴·그림·제한은 이 모듈 규칙을 적용합니다.
 *
 * <ul>
 * <li>글꼴: 설정된 글꼴 폴더의 글꼴만 사용 (없는 글꼴은 대체 글꼴 → 기본 글꼴)</li>
 * <li>그림: 머리글로 크기를 먼저 확인해 화소 수·개수 제한을 넘으면 생략. EMF/WMF는 시간 제한을 두고 그림으로 변환</li>
 * <li>도형 하나를 그리다 오류가 나면 그 도형만 생략하고 경고에 기록</li>
 * <li>숨긴 슬라이드는 PowerPoint "PDF로 저장"과 같이 제외</li>
 * </ul>
 */
public final class SlideRenderer {

    /** 슬라이드를 받을 출력 */
    interface Target {
        /** 새 슬라이드 (크기 pt). 반환한 Graphics2D에 그림 */
        VectorGraphics2D begin(float width, float height) throws IOException;

        void end() throws IOException;

        /** 글자 폭 계산용 PDF 문서와 글꼴 (차트 배치) */
        org.apache.pdfbox.pdmodel.PDDocument document();

        DocFonts fonts();
    }

    /** 그리기 중 제한 초과 (Graphics2D 메서드는 checked 예외를 던질 수 없어 감쌈) */
    static final class LimitError extends RuntimeException {
        private static final long serialVersionUID = 1L;
        final ConversionLimitException cause;

        LimitError(ConversionLimitException cause) {
            super(cause.getMessage());
            this.cause = cause;
        }
    }

    private final XlsxToPdfConverter engine;
    private final ConversionOptions options;
    private final ConversionReport report;
    private final long deadline;
    private final Set<String> warned = new HashSet<String>();
    /** 지금 그리는 슬라이드와 번호 (도형 위치 표시용: 이 슬라이드의 도형만, 번호는 숨긴 슬라이드 포함) */
    private XSLFSlide currentSlide;
    private int currentSlideNo;
    private Target target;
    /** 테마별 차트 문맥 (테마 색·글꼴) */
    private final java.util.Map<Object, Context> chartContexts = new java.util.IdentityHashMap<Object, Context>();
    private org.apache.poi.xssf.usermodel.XSSFWorkbook chartBook;

    SlideRenderer(XlsxToPdfConverter engine, ConversionReport report) {
        this.engine = engine;
        this.options = engine.options();
        this.report = report;
        this.deadline = System.currentTimeMillis() + options.getTimeoutSeconds() * 1000L;
    }

    /** 검사를 통과한 pptx를 그림. @return 출력한 슬라이드 수 */
    int render(Path pptx, Target target) throws IOException {
        this.target = target;
        OPCPackage pkg;
        try {
            pkg = OPCPackage.open(pptx.toFile(), PackageAccess.READ);
        } catch (InvalidFormatException | RuntimeException e) {
            throw new XlsxSecurityException("pptx 파일을 열 수 없습니다.", e);
        }
        SlideImages images = new SlideImages();
        try {
            XMLSlideShow ppt;
            try {
                ppt = new XMLSlideShow(pkg);
            } catch (RuntimeException e) {
                throw new XlsxSecurityException("pptx 파일을 읽을 수 없습니다.", e);
            }
            float w;
            float h;
            try {
                w = ppt.getCTPresentation().getSldSz().getCx() / 12700f;
                h = ppt.getCTPresentation().getSldSz().getCy() / 12700f;
            } catch (RuntimeException e) {
                Dimension d = ppt.getPageSize();
                w = d.width;
                h = d.height;
            }
            if (!(w > 0 && h > 0 && w <= 14400 && h <= 14400)) {
                throw new XlsxSecurityException("슬라이드 크기가 올바르지 않습니다.");
            }
            int count = 0;
            int hidden = 0;
            FontManager fonts = new FontManager();
            SlideDrawFactory factory = new SlideDrawFactory(fonts);
            int slideNo = 0;
            for (XSLFSlide slide : ppt.getSlides()) {
                check();
                slideNo++;   // 숨긴 슬라이드도 셈 (FieldLocator 번호 = 프레젠테이션 순서)
                if (slide.isHidden()) {
                    hidden++;
                    continue;
                }
                if (count >= options.getMaxPages()) {
                    throw new ConversionLimitException("슬라이드 수가 제한(" + options.getMaxPages() + "쪽)을 초과합니다.");
                }
                VectorGraphics2D g = target.begin(w, h);
                g.setRenderingHint(Drawable.DRAW_FACTORY, factory);
                g.setRenderingHint(Drawable.FONT_HANDLER, fonts);
                g.setRenderingHint(Drawable.IMAGE_RENDERER, images);
                g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
                g.setRenderingHint(RenderingHints.KEY_RENDERING, RenderingHints.VALUE_RENDER_QUALITY);
                g.setRenderingHint(RenderingHints.KEY_FRACTIONALMETRICS, RenderingHints.VALUE_FRACTIONALMETRICS_ON);
                g.setRenderingHint(RenderingHints.KEY_TEXT_ANTIALIASING, RenderingHints.VALUE_TEXT_ANTIALIAS_ON);
                currentSlide = slide;
                currentSlideNo = slideNo;
                try {
                    slide.draw(g);
                } catch (LimitError e) {
                    throw e.cause;
                } catch (RuntimeException | LinkageError e) {
                    warnOnce("슬라이드 " + (count + 1) + "의 일부를 그릴 수 없음 (" + e.getClass().getSimpleName() + ")");
                }
                target.end();
                count++;
            }
            if (hidden > 0) {
                report.warn("숨긴 슬라이드 " + hidden + "개는 제외함");
            }
            return count;
        } finally {
            images.close();
            pkg.revert();
            if (chartBook != null) {
                try {
                    chartBook.close();
                } catch (IOException e) {
                    // 메모리 통합 문서
                }
                chartBook = null;
            }
        }
    }

    private void check() throws ConversionLimitException {
        if (System.currentTimeMillis() > deadline) {
            throw new ConversionLimitException("변환 시간이 제한(" + options.getTimeoutSeconds() + "초)을 초과했습니다.");
        }
    }

    private void warnOnce(String message) {
        if (warned.add(message) && warned.size() < 200) {
            report.warn(message);
        }
    }

    // ================================================================== 그리기 객체 공장

    /**
     * POI 그리기 공장을 바꿔 끼워 도형 종류별로 이 모듈의 그리기를 씀.
     * 글자 상자·도형 글자는 {@link SlideText}(PowerPoint 줄 배치 규칙), 표는 {@link SlideTable}, 차트는 {@link ChartPainter},
     * SmartArt는 {@link SlideDiagram}의 그림 그룹. 모든 도형은 오류가 나도 그 도형만 생략하도록 감쌈.
     */
    private final class SlideDrawFactory extends DrawFactory {
        private final SlideText text;
        private final SlideText.Fonts textFonts;

        /** @param fonts 글꼴 폴더 기준 글꼴 관리자 (글자 배치와 출력이 같은 글꼴을 쓰게) */
        SlideDrawFactory(final FontManager fonts) {
            textFonts = new SlideText.Fonts() {
                @Override
                public String map(String typeface) {
                    String f = fonts.map(typeface);
                    AwtFonts.ensure(engine.fontRegistry(), f);
                    return f;
                }

                @Override
                public String fallback() {
                    String f = engine.getDefaultFontFamily();
                    AwtFonts.ensure(engine.fontRegistry(), f);
                    return f;
                }
            };
            text = new SlideText(textFonts, options.isHyperlinks());
        }

        /** 차트: 엑셀 변환과 같은 ChartPainter로 그림 (값은 차트에 저장된 값) */
        private void chart(Graphics2D g, XSLFGraphicFrame f) {
            Rectangle2D a = f.getAnchor();
            if (a == null || a.getWidth() <= 0 || a.getHeight() <= 0) {
                return;
            }
            org.apache.poi.xslf.usermodel.XSLFChart ch = f.getChart();
            if (ch == null) {
                return;
            }
            Context ctx = chartContext(f.getSheet());
            GraphicsCanvas cv = new GraphicsCanvas(g, textFonts);
            try {
                new ChartPainter(ctx).draw(cv, ch.getPackagePart(), (float) a.getX(), (float) a.getY(),
                        (float) a.getWidth(), (float) a.getHeight(), 1f);
            } catch (IOException e) {
                warnOnce("차트를 그릴 수 없어 생략함");
            } finally {
                cv.restoreAll();
            }
        }

        /** 모든 도형: 시간 제한 확인 후 오류에 안전한 래퍼로 감쌈 */
        @Override
        public Drawable getDrawable(org.apache.poi.sl.usermodel.Shape<?, ?> shape) {
            try {
                check();
            } catch (ConversionLimitException e) {
                throw new LimitError(e);
            }
            Drawable d;
            if (shape instanceof XSLFGraphicFrame && !(shape instanceof org.apache.poi.xslf.usermodel.XSLFTable)) {
                d = frame((XSLFGraphicFrame) shape);
            } else {
                d = super.getDrawable(shape);
            }
            return new SafeDrawable(d, shape);
        }

        /** 그래픽 틀: 차트(설정에 따라 생략), SmartArt(미리 그린 그림 그룹), 그 밖은 POI 기본 */
        private Drawable frame(final XSLFGraphicFrame f) {
            if (f.hasChart() && !options.isRenderCharts()) {
                return new org.apache.poi.sl.draw.DrawGraphicalFrame(f) {
                    @Override
                    public void draw(Graphics2D g) {
                        // 차트 그리기 꺼짐
                    }
                };
            }
            if (f.hasChart()) {
                return new org.apache.poi.sl.draw.DrawGraphicalFrame(f) {
                    @Override
                    public void draw(Graphics2D g) {
                        chart(g, f);
                    }
                };
            }
            String uri = graphicUri(f);
            if (uri != null && uri.endsWith("/diagram")) {
                SlideDiagram.Result d = SlideDiagram.build(f);
                if (d != null) {
                    if (d.droppedPictures) {
                        warnOnce("SmartArt 안의 그림은 생략함");
                    }
                    return getDrawable(d.group);
                }
                if (f.getFallbackPicture() == null) {
                    warnOnce("SmartArt를 읽을 수 없어 생략함");
                }
            } else if (uri != null && uri.endsWith("/chart") && !f.hasChart()) {
                warnOnce("차트를 읽을 수 없어 생략함");
            }
            return super.getDrawable((GraphicalFrame<?, ?>) f);
        }

        /** 글상자: 글자를 SlideText로 그림 */
        @Override
        public org.apache.poi.sl.draw.DrawTextBox getDrawable(final org.apache.poi.sl.usermodel.TextBox<?, ?> ts) {
            return new org.apache.poi.sl.draw.DrawTextBox(ts) {
                @Override
                public void drawContent(Graphics2D g) {
                    text.draw(g, ts);
                }

                @Override
                protected java.awt.Paint getFillPaint(Graphics2D g) {
                    java.awt.Paint p = patternOf(ts);
                    return p != null ? p : super.getFillPaint(g);
                }

                @Override
                protected java.awt.Paint getLinePaint(Graphics2D g) {
                    return new SlidePaint(ts).getPaint(g, ts.getStrokeStyle().getPaint());
                }
            };
        }

        /** 글자가 있는 도형: 도형은 POI, 글자는 SlideText */
        @Override
        public org.apache.poi.sl.draw.DrawTextShape getDrawable(final org.apache.poi.sl.usermodel.TextShape<?, ?> ts) {
            return new org.apache.poi.sl.draw.DrawTextShape(ts) {
                @Override
                public void drawContent(Graphics2D g) {
                    text.draw(g, ts);
                }

                @Override
                protected java.awt.Paint getFillPaint(Graphics2D g) {
                    java.awt.Paint p = patternOf(ts);
                    return p != null ? p : super.getFillPaint(g);
                }

                @Override
                protected java.awt.Paint getLinePaint(Graphics2D g) {
                    return new SlidePaint(ts).getPaint(g, ts.getStrokeStyle().getPaint());
                }
            };
        }

        /** 자유형 도형: 글자는 SlideText */
        @Override
        public org.apache.poi.sl.draw.DrawFreeformShape getDrawable(
                final org.apache.poi.sl.usermodel.FreeformShape<?, ?> ts) {
            return new org.apache.poi.sl.draw.DrawFreeformShape(ts) {
                @Override
                public void drawContent(Graphics2D g) {
                    text.draw(g, ts);
                }

                @Override
                protected java.awt.Paint getFillPaint(Graphics2D g) {
                    java.awt.Paint p = patternOf(ts);
                    return p != null ? p : super.getFillPaint(g);
                }

                @Override
                protected java.awt.Paint getLinePaint(Graphics2D g) {
                    return new SlidePaint(ts).getPaint(g, ts.getStrokeStyle().getPaint());
                }
            };
        }

        /** 그림 도형: 채우기·테두리를 먼저 그리고 그림을 마지막에 (PowerPoint 순서) */
        @Override
        public org.apache.poi.sl.draw.DrawPictureShape getDrawable(
                final org.apache.poi.sl.usermodel.PictureShape<?, ?> ps) {
            return new org.apache.poi.sl.draw.DrawPictureShape(ps) {
                private boolean later;

                /** 채우기 → 테두리 → 그림 (PowerPoint는 그림이 테두리 안쪽 절반을 덮지 않음) */
                @Override
                public void draw(Graphics2D g) {
                    later = true;
                    try {
                        super.draw(g);
                    } finally {
                        later = false;
                    }
                    picture(g);
                }

                @Override
                public void drawContent(Graphics2D g) {
                    if (!later) {
                        picture(g);
                    }
                }

                private void picture(Graphics2D g) {
                    Object r = g.getRenderingHint(Drawable.IMAGE_RENDERER);
                    SlideImages si = r instanceof SlideImages ? (SlideImages) r : null;
                    if (si != null && ps instanceof org.apache.poi.xslf.usermodel.XSLFPictureShape) {
                        si.setEffects(Effects.of(SlidePaint.first(
                                ((org.apache.poi.xslf.usermodel.XSLFPictureShape) ps).getXmlObject(), "./*/a:blip")));
                    }
                    try {
                        super.drawContent(g);
                    } finally {
                        if (si != null) {
                            si.setEffects(null);
                        }
                    }
                }

                /** 그림 도형의 채우기: 도형 속성의 단색·무늬만 (POI는 그림 자체를 채우기로 봄) */
                @Override
                protected java.awt.Paint getFillPaint(Graphics2D g) {
                    return pictureFillOf(ps);
                }

                @Override
                protected java.awt.Paint getLinePaint(Graphics2D g) {
                    return new SlidePaint(ps).getPaint(g, ps.getStrokeStyle().getPaint());
                }
            };
        }

        /** 표: SlideTable로 그림 (POI 4.1.2 표 셀 높이·테두리 오류 보정) */
        @Override
        public org.apache.poi.sl.draw.DrawTableShape getDrawable(final org.apache.poi.sl.usermodel.TableShape<?, ?> ts) {
            return new org.apache.poi.sl.draw.DrawTableShape(ts) {
                @Override
                public void draw(Graphics2D g) {
                    if (ts instanceof org.apache.poi.xslf.usermodel.XSLFTable) {
                        SlideTable.draw(g, (org.apache.poi.xslf.usermodel.XSLFTable) ts, text);
                    } else {
                        super.draw(g);
                    }
                }
            };
        }

        @Override
        public org.apache.poi.sl.draw.DrawPaint getPaint(org.apache.poi.sl.usermodel.PlaceableShape<?, ?> shape) {
            return new SlidePaint(shape, patterns.get(shape));
        }

        /** 무늬 채우기 (도형마다 한 번 계산) */
        private final java.util.Map<Object, java.awt.Paint> patterns = new java.util.IdentityHashMap<Object, java.awt.Paint>();

        /** 그림 도형의 채우기 (무늬 또는 단색). POI가 채울 때 다시 묻는 칠도 이것으로 */
        java.awt.Paint pictureFillOf(org.apache.poi.sl.usermodel.Shape<?, ?> s) {
            if (!patterns.containsKey(s)) {
                java.awt.Paint p = SlidePaint.pattern(s);
                patterns.put(s, p != null ? p : SlidePaint.solidFill(s));
            }
            return patterns.get(s);
        }

        java.awt.Paint patternOf(org.apache.poi.sl.usermodel.Shape<?, ?> s) {
            if (!patterns.containsKey(s)) {
                patterns.put(s, SlidePaint.pattern(s));
            }
            return patterns.get(s);
        }

        @Override
        public DrawTextFragment getTextFragment(TextLayout layout, AttributedString str) {
            return new TextFragment(layout, str);
        }
    }

    /** 슬라이드 테마의 색·글꼴로 차트 문맥 만들기 (빈 통합 문서: 차트 값은 차트 XML의 저장 값 사용) */
    private Context chartContext(org.apache.poi.xslf.usermodel.XSLFSheet sheet) {
        org.apache.poi.xslf.usermodel.XSLFTheme theme = sheet.getTheme();
        Object key = theme == null ? this : theme;
        Context c = chartContexts.get(key);
        if (c != null) {
            return c;
        }
        String[] names = {"lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
            "accent6", "hlink", "folHlink"};
        java.awt.Color[] colors = new java.awt.Color[names.length];
        String minor = null;
        String major = null;
        if (theme != null) {
            for (int i = 0; i < names.length; i++) {
                colors[i] = themeColor(theme, names[i]);
            }
            boolean korean = options.getLocale() != null && "ko".equals(options.getLocale().getLanguage());
            minor = themeFont(theme, "minorFont", korean);
            major = themeFont(theme, "majorFont", korean);
        }
        if (minor == null) {
            minor = engine.getDefaultFontFamily();
        }
        if (chartBook == null) {
            chartBook = new org.apache.poi.xssf.usermodel.XSSFWorkbook();
        }
        chartBook.getFontAt(0).setFontName(minor);
        c = new Context(options, report, chartBook, target.document(), target.fonts(),
                new Colors(colors, minor, major == null ? minor : major));
        chartContexts.put(key, c);
        return c;
    }

    /** 테마 색 이름(dk1, accent1 …) → 색 (없으면 null) */
    private static java.awt.Color themeColor(org.apache.poi.xslf.usermodel.XSLFTheme theme, String name) {
        try {
            org.openxmlformats.schemas.drawingml.x2006.main.CTColor c = theme.getCTColor(name);
            if (c == null) {
                return null;
            }
            byte[] v = c.isSetSrgbClr() ? c.getSrgbClr().getVal()
                    : c.isSetSysClr() && c.getSysClr().isSetLastClr() ? c.getSysClr().getLastClr() : null;
            return v == null || v.length < 3 ? null : new java.awt.Color(v[0] & 0xFF, v[1] & 0xFF, v[2] & 0xFF);
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** 테마 글꼴: 한국어이면 한글(Hang) 글꼴, 없으면 라틴 글꼴 */
    private static String themeFont(org.apache.poi.xslf.usermodel.XSLFTheme theme, String which, boolean korean) {
        try {
            org.apache.xmlbeans.XmlObject root = theme.getXmlObject();
            if (korean) {
                org.apache.xmlbeans.XmlObject h = SlidePaint.first(root,
                        "./a:themeElements/a:fontScheme/a:" + which + "/a:font[@script='Hang']");
                String t = h == null ? null : attrText(h, "typeface");
                if (t != null && !t.isEmpty()) {
                    return t;
                }
            }
            org.apache.xmlbeans.XmlObject l = SlidePaint.first(root,
                    "./a:themeElements/a:fontScheme/a:" + which + "/a:latin");
            String t = l == null ? null : attrText(l, "typeface");
            return t == null || t.isEmpty() ? null : t;
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** XML 객체의 속성 값 */
    private static String attrText(org.apache.xmlbeans.XmlObject o, String name) {
        org.apache.xmlbeans.XmlCursor c = o.newCursor();
        try {
            return c.getAttributeText(new javax.xml.namespace.QName(name));
        } finally {
            c.dispose();
        }
    }

    /** 그래픽 틀의 종류 URI (차트, SmartArt, 표 …) */
    private static String graphicUri(XSLFGraphicFrame f) {
        try {
            org.apache.xmlbeans.XmlObject x = f.getXmlObject();
            org.apache.xmlbeans.XmlCursor c = x.newCursor();
            try {
                if (c.toChild(new javax.xml.namespace.QName("http://schemas.openxmlformats.org/drawingml/2006/main",
                        "graphic")) && c.toChild(new javax.xml.namespace.QName(
                                "http://schemas.openxmlformats.org/drawingml/2006/main", "graphicData"))) {
                    return c.getAttributeText(new javax.xml.namespace.QName("uri"));
                }
            } finally {
                c.dispose();
            }
        } catch (RuntimeException e) {
            return null;
        }
        return null;
    }

    /** 글자 조각: 레이아웃(양쪽 맞춤 포함)을 벡터 출력에 그대로 넘김 */
    private static final class TextFragment extends DrawTextFragment {
        private double px;
        private double py;

        TextFragment(TextLayout layout, AttributedString str) {
            super(layout, str);
        }

        @Override
        public void setPosition(double x, double y) {
            super.setPosition(x, y);
            px = x;
            py = y;
        }

        @Override
        public void draw(Graphics2D graphics) {
            AttributedString s = getAttributedString();
            if (s == null) {
                return;
            }
            if (graphics instanceof VectorGraphics2D) {
                TextLayout l = getLayout();
                ((VectorGraphics2D) graphics).drawTextLayout(l, s.getIterator(), (float) px,
                        (float) (py + l.getAscent()));
            } else {
                super.draw(graphics);
            }
        }
    }

    /** 도형 하나의 오류가 슬라이드 전체를 망치지 않도록 감쌈 */
    private final class SafeDrawable implements Drawable {
        private final Drawable d;
        private final org.apache.poi.sl.usermodel.Shape<?, ?> shape;

        SafeDrawable(Drawable d, org.apache.poi.sl.usermodel.Shape<?, ?> shape) {
            this.d = d;
            this.shape = shape;
        }

        @Override
        public void applyTransform(Graphics2D g) {
            guard(g, 0);
        }

        @Override
        public void draw(Graphics2D g) {
            guard(g, 1);
        }

        @Override
        public void drawContent(Graphics2D g) {
            guard(g, 2);
        }

        /** POI 그리기 호출을 감싸 오류가 나면 그래픽 상태를 되돌리고 경고 (제한 초과는 그대로 던짐) */
        private void guard(Graphics2D g, int what) {
            String outerLoc = null;
            boolean located = what != 0 && g instanceof VectorGraphics2D && options.isHtmlFieldLocators()
                    && shape.getSheet() == currentSlide && shape.getShapeId() > 0;
            if (located) {
                // 이 슬라이드의 도형이면 글자에 위치 표시 (마스터·레이아웃 도형은 제외)
                VectorGraphics2D vg = (VectorGraphics2D) g;
                outerLoc = vg.locator;
                vg.setLocator(FieldLocator.pptxShape(currentSlideNo, shape.getShapeId()).toString());
            }
            try {
                guardDraw(g, what);
            } finally {
                if (located) {
                    ((VectorGraphics2D) g).setLocator(outerLoc);
                }
            }
        }

        private void guardDraw(Graphics2D g, int what) {
            AffineTransform t = g.getTransform();
            Shape c = g.getClip();
            Paint p = g.getPaint();
            Stroke s = g.getStroke();
            Composite cp = g.getComposite();
            try {
                if (what == 0) {
                    d.applyTransform(g);
                } else if (what == 1) {
                    d.draw(g);
                } else {
                    d.drawContent(g);
                }
            } catch (LimitError e) {
                throw e;
            } catch (RuntimeException | LinkageError | StackOverflowError e) {
                String name = shape.getShapeName();
                warnOnce("도형을 그릴 수 없어 생략함" + (name == null || name.isEmpty() ? "" : ": " + abbreviate(name))
                        + " (" + e.getClass().getSimpleName() + ")");
                g.setTransform(t);
                g.setClip(c);
                g.setPaint(p);
                g.setStroke(s);
                g.setComposite(cp);
            }
        }
    }

    private static String abbreviate(String s) {
        return s.length() > 40 ? s.substring(0, 40) + "..." : s;
    }

    // ================================================================== 글꼴

    /** 설정된 글꼴 폴더의 글꼴로만 배치·출력 */
    private final class FontManager implements DrawFontManager {
        private final DrawFontManagerDefault def = new DrawFontManagerDefault();

        @Override
        public FontInfo getMappedFont(Graphics2D graphics, FontInfo fontInfo) {
            String tf = fontInfo == null ? null : fontInfo.getTypeface();
            String mapped = map(tf);
            return mapped.equals(tf) ? fontInfo : new Info(mapped);
        }

        @Override
        public FontInfo getFallbackFont(Graphics2D graphics, FontInfo fontInfo) {
            return new Info(engine.getDefaultFontFamily());
        }

        @Override
        public String mapFontCharset(Graphics2D graphics, FontInfo fontInfo, String text) {
            return def.mapFontCharset(graphics, fontInfo, text);
        }

        @Override
        public Font createAWTFont(Graphics2D graphics, FontInfo fontInfo, double size, boolean bold, boolean italic) {
            String fam = map(fontInfo == null ? null : fontInfo.getTypeface());
            AwtFonts.ensure(engine.fontRegistry(), fam);
            int style = (bold ? Font.BOLD : 0) | (italic ? Font.ITALIC : 0);
            return new Font(fam, style, 1).deriveFont((float) size);
        }

        /** 글꼴 이름 → 실제로 쓸 글꼴 (폴더에 있으면 그대로, 없으면 이름 바꿔 쓰기 표, 그래도 없으면 기본 글꼴 + 경고) */
        private String map(String typeface) {
            FontRegistry reg = engine.fontRegistry();
            if (typeface != null && !typeface.isEmpty()) {
                if (reg.contains(typeface)) {
                    return typeface;
                }
                String sub = options.getFontSubstitutes().get(typeface);
                if (sub == null) {
                    for (java.util.Map.Entry<String, String> e : options.getFontSubstitutes().entrySet()) {
                        if (e.getKey().equalsIgnoreCase(typeface)) {
                            sub = e.getValue();
                        }
                    }
                }
                if (sub != null && reg.contains(sub)) {
                    return sub;
                }
                warnOnce("서버에 없는 글꼴을 기본 글꼴로 대체: " + typeface);
            }
            return engine.getDefaultFontFamily();
        }
    }

    /** POI에 넘기는 글꼴 정보 (이름만) */
    private static final class Info implements FontInfo {
        private final String typeface;

        Info(String typeface) {
            this.typeface = typeface;
        }

        @Override
        public String getTypeface() {
            return typeface;
        }
    }

    /** AWT(글자 배치 계산)에 글꼴 폴더의 글꼴을 등록 */
    public static final class AwtFonts {
        private static final Set<String> DONE = new HashSet<String>();
        private static Set<String> system;

        private AwtFonts() {
        }

        /** 글꼴을 AWT에 한 번만 등록 (JVM 전역이므로 동기화, 시스템 글꼴과 이름이 같으면 등록하지 않음) */
        public static synchronized void ensure(FontRegistry reg, String family) {
            String k = FontRegistry.key(family);
            if (!DONE.add(k)) {
                return;
            }
            if (system == null) {
                system = new HashSet<String>();
                GraphicsEnvironment ge = GraphicsEnvironment.getLocalGraphicsEnvironment();
                for (String f : ge.getAvailableFontFamilyNames(Locale.ROOT)) {
                    system.add(FontRegistry.key(f));
                }
                for (String f : ge.getAvailableFontFamilyNames()) {
                    system.add(FontRegistry.key(f));
                }
            }
            if (system.contains(k)) {
                return;
            }
            for (boolean b : new boolean[] {false, true}) {
                for (boolean i : new boolean[] {false, true}) {
                    FontRegistry.Face face = reg.find(family, b, i);
                    if (face == null || face.collection || (b && !face.bold) || (i && !face.italic)) {
                        continue;
                    }
                    try {
                        Font f = Font.createFont(Font.TRUETYPE_FONT, face.file);
                        GraphicsEnvironment.getLocalGraphicsEnvironment().registerFont(f);
                    } catch (FontFormatException | IOException | RuntimeException e) {
                        // 배치 계산만 기본 글꼴로
                    }
                }
            }
        }
    }

    // ================================================================== 그림

    /** 그림 수 (모든 그림 렌더러가 함께 셈: 제한 우회 방지) */
    private int imageCount;
    /** EMF/WMF 변환 스레드 (공유) */
    private ExecutorService worker;

    /** 그림 렌더러: 제한 확인, JPEG·PNG 원본 유지, EMF/WMF 시간 제한 */
    final class SlideImages implements ImageRenderer, SlidePaint.Textures {
        private byte[] data;
        private String type;
        private BufferedImage img;
        private int width;
        private int height;
        private double alpha = 1;
        private final java.util.Map<BufferedImage, byte[]> sources = new java.util.IdentityHashMap<BufferedImage, byte[]>();

        @Override
        public boolean canRender(String contentType) {
            // SVG는 그리지 않음: POI가 같은 그림의 PNG 대체본으로 넘어가게 함.
            // 나머지는 모두 이 렌더러에서 처리 (POI 기본 렌더러의 무제한 해독을 막음)
            return contentType == null || !contentType.toLowerCase(Locale.ROOT).contains("svg");
        }

        /** 그림 효과 (밝기·대비·회색조·흑백·투명 색·투명도). 그림 도형을 그리는 동안만 설정 */
        private Effects fx;

        void setEffects(Effects e) {
            fx = e;
        }

        /** 그림 스트림 읽기 (크기 제한) */
        @Override
        public void loadImage(InputStream data, String contentType) throws IOException {
            java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
            byte[] b = new byte[16384];
            int n;
            long total = 0;
            while ((n = data.read(b)) >= 0) {
                total += n;
                if (total > 256L << 20) {
                    throw new IOException("그림이 너무 큽니다.");
                }
                out.write(b, 0, n);
            }
            loadImage(out.toByteArray(), contentType);
        }

        /** 그림 데이터 확인: 개수 제한, 지원 형식, 머리글로 화소 수 제한 (넘으면 생략 + 경고) */
        @Override
        public void loadImage(byte[] bytes, String contentType) throws IOException {
            data = null;
            type = null;
            img = null;
            width = 0;
            height = 0;
            alpha = 1;
            if (bytes == null || bytes.length == 0) {
                return;
            }
            if (++imageCount > options.getMaxImages()) {
                warnOnce("그림 수가 제한(" + options.getMaxImages() + "개)을 넘어 나머지 그림은 생략함");
                return;
            }
            String kind = kind(bytes);
            if (kind == null) {
                warnOnce("지원하지 않는 그림 형식은 생략함 (" + contentType + ")");
                return;
            }
            if (kind.equals("emf") || kind.equals("wmf")) {
                if (!options.isRenderVectorImages()) {
                    warnOnce("EMF/WMF 그림은 설정에 따라 생략함");
                    return;
                }
                data = bytes;
                type = kind;
                return;   // 그릴 때 크기에 맞춰 변환
            }
            int[] dim = dimensions(bytes);
            if (dim == null || dim[0] <= 0 || dim[1] <= 0) {
                warnOnce("그림을 읽을 수 없어 생략함");
                return;
            }
            if ((long) dim[0] * dim[1] > options.getMaxImagePixels()) {
                warnOnce("그림 화소 수가 제한을 넘어 생략함 (" + dim[0] + "x" + dim[1] + ")");
                return;
            }
            data = bytes;
            type = kind;
            width = dim[0];
            height = dim[1];
        }

        /** 해독한 그림 (필요할 때만 해독) */
        private BufferedImage decoded() {
            if (img == null && data != null && !type.equals("emf") && !type.equals("wmf")) {
                try {
                    img = ImageIO.read(new ByteArrayInputStream(data));
                } catch (IOException | RuntimeException e) {
                    img = null;
                }
                if (img == null) {
                    warnOnce("그림을 해독할 수 없어 생략함 (" + type + ")");
                    data = null;
                } else {
                    sources.put(img, data);
                }
            }
            return img;
        }

        /** 원본 바이트 (텍스처 채우기 그림을 원본으로 넣을 때) */
        byte[] sourceOf(BufferedImage bi) {
            return sources.get(bi);
        }

        @Override
        public Rectangle2D getNativeBounds() {
            return getBounds();
        }

        @Override
        public Rectangle2D getBounds() {
            if (type != null && (type.equals("emf") || type.equals("wmf"))) {
                return new Rectangle2D.Double(0, 0, 400, 300);
            }
            return new Rectangle2D.Double(0, 0, width, height);
        }

        @Override
        public void setAlpha(double alpha) {
            this.alpha = alpha;
        }

        @Override
        public BufferedImage getImage() {
            if (type != null && (type.equals("emf") || type.equals("wmf"))) {
                return vector(800, 600);
            }
            return decoded();
        }

        /** 그림 (EMF/WMF는 그 크기로 시간 제한 변환) */
        @Override
        public BufferedImage getImage(Dimension2D dim) {
            if (type != null && (type.equals("emf") || type.equals("wmf"))) {
                return vector((int) Math.ceil(dim.getWidth()), (int) Math.ceil(dim.getHeight()));
            }
            BufferedImage bi = decoded();
            if (bi == null) {
                return null;
            }
            int w = (int) Math.max(1, Math.min(8000, Math.round(dim.getWidth())));
            int h = (int) Math.max(1, Math.min(8000, Math.round(dim.getHeight())));
            if (w == bi.getWidth() && h == bi.getHeight()) {
                return bi;
            }
            BufferedImage out = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB);
            Graphics2D g = out.createGraphics();
            g.setRenderingHint(RenderingHints.KEY_INTERPOLATION, RenderingHints.VALUE_INTERPOLATION_BICUBIC);
            g.drawImage(bi, 0, 0, w, h, null);
            g.dispose();
            return out;
        }

        @Override
        public boolean drawImage(Graphics2D graphics, Rectangle2D anchor) {
            return drawImage(graphics, anchor, null);
        }

        /** 그림 그리기 (자르기 반영, 벡터 출력이면 JPEG는 다시 압축하지 않고 원본 데이터를 넣음) */
        @Override
        public boolean drawImage(Graphics2D graphics, Rectangle2D anchor, Insets clip) {
            if (data == null || anchor.getWidth() <= 0 || anchor.getHeight() <= 0) {
                return false;
            }
            boolean clipped = clip != null && (clip.top != 0 || clip.left != 0 || clip.bottom != 0 || clip.right != 0);
            Insets c = clip == null ? new Insets(0, 0, 0, 0) : clip;
            BufferedImage bi;
            byte[] encoded = null;
            String ct = null;
            int iw;
            int ih;
            if (type.equals("emf") || type.equals("wmf")) {
                // 장치 크기의 2배 해상도로 변환
                AffineTransform t = graphics.getTransform();
                double sc = Math.sqrt(Math.abs(t.getDeterminant()));
                double cw = (100000 - c.left - c.right) / 100000.0;
                double ch = (100000 - c.top - c.bottom) / 100000.0;
                int pw = (int) Math.max(1, Math.min(4000, Math.ceil(anchor.getWidth() / Math.max(0.01, cw) * sc * 2)));
                int ph = (int) Math.max(1, Math.min(4000, Math.ceil(anchor.getHeight() / Math.max(0.01, ch) * sc * 2)));
                bi = vector(pw, ph);
                if (bi == null) {
                    return false;
                }
                iw = bi.getWidth();
                ih = bi.getHeight();
            } else {
                iw = width;
                ih = height;
                if (fx != null && fx.changesPixels()) {
                    bi = decoded();
                    if (bi == null) {
                        return false;
                    }
                    bi = fx.apply(bi);   // 효과를 적용한 그림 (원본 바이트는 쓰지 않음)
                    if (type.equals("jpeg") && !bi.getColorModel().hasAlpha()) {
                        // 사진: 다시 JPEG로 (무손실로 넣으면 크기가 몇 배가 됨)
                        encoded = jpeg(bi);
                        if (encoded != null) {
                            ct = "image/jpeg";
                        }
                    }
                } else {
                    if (type.equals("jpeg") || type.equals("png")) {
                        encoded = data;
                        ct = "image/" + type;
                    }
                    bi = type.equals("jpeg") && graphics instanceof VectorGraphics2D ? null : decoded();
                    if (bi == null && encoded == null) {
                        return false;
                    }
                }
            }
            double cw = (100000 - c.left - c.right) / 100000.0;
            double ch = (100000 - c.top - c.bottom) / 100000.0;
            if (cw <= 0 || ch <= 0) {
                return false;
            }
            double sx = anchor.getWidth() / (iw * cw);
            double sy = anchor.getHeight() / (ih * ch);
            double tx = anchor.getX() - iw * sx * c.left / 100000.0;
            double ty = anchor.getY() - ih * sy * c.top / 100000.0;
            AffineTransform at = new AffineTransform(sx, 0, 0, sy, tx, ty);
            Shape oldClip = graphics.getClip();
            Composite oldComp = graphics.getComposite();
            if (clipped) {
                graphics.clip(anchor.getBounds2D());
            }
            double a = alpha * (fx == null ? 1 : fx.alpha);
            if (a < 1) {
                Composite cur = graphics.getComposite();
                float base = cur instanceof AlphaComposite ? ((AlphaComposite) cur).getAlpha() : 1f;
                graphics.setComposite(AlphaComposite.getInstance(AlphaComposite.SRC_OVER,
                        (float) Math.max(0, Math.min(1, a)) * base));
            }
            try {
                if (graphics instanceof VectorGraphics2D) {
                    ((VectorGraphics2D) graphics).drawImageData(bi, encoded, ct, iw, ih, at);
                } else if (bi != null) {
                    graphics.drawRenderedImage(bi, at);
                }
            } finally {
                graphics.setClip(oldClip);
                graphics.setComposite(oldComp);
            }
            return true;
        }

        /** EMF/WMF → 그림 (별도 스레드, 시간 제한) */
        private BufferedImage vector(final int pw, final int ph) {
            if (data == null) {
                return null;
            }
            final byte[] bytes = data;
            final String ext = type;
            if (worker == null) {
                worker = Executors.newSingleThreadExecutor(new ThreadFactory() {
                    @Override
                    public Thread newThread(Runnable r) {
                        Thread t = new Thread(r, "pptx2pdf-vector");
                        t.setDaemon(true);
                        return t;
                    }
                });
            }
            Future<BufferedImage> f = worker.submit(new Callable<BufferedImage>() {
                @Override
                public BufferedImage call() throws Exception {
                    return VectorImages.render(bytes, ext, new Dimension(Math.max(1, pw), Math.max(1, ph)));
                }
            });
            try {
                return f.get(options.getVectorImageTimeoutMillis(), TimeUnit.MILLISECONDS);
            } catch (TimeoutException e) {
                f.cancel(true);
                worker.shutdownNow();
                worker = null;
                warnOnce("EMF/WMF 그림 처리 시간 초과로 생략");
            } catch (Exception | LinkageError e) {
                warnOnce("EMF/WMF 그림을 표시할 수 없음");
            }
            return null;
        }

        void close() {
            if (worker != null) {
                worker.shutdownNow();
                worker = null;
            }
        }

        /** 그림 채우기(늘이기): 원본 그림을 도형 영역에 맞춰 그리는 칠. 그릴 수 없으면 투명 */
        @Override
        public java.awt.Paint stretch(org.apache.poi.sl.usermodel.PaintStyle.TexturePaint fill, Rectangle2D bounds) {
            SlideImages one = new SlideImages();
            try (InputStream in = fill.getImageData()) {
                if (in == null) {
                    return new java.awt.Color(0, 0, 0, 0);
                }
                one.loadImage(in, fill.getContentType());
            } catch (IOException | RuntimeException e) {
                warnOnce("채우기 그림을 읽을 수 없어 생략함");
                return new java.awt.Color(0, 0, 0, 0);
            }
            if (one.data == null) {
                return new java.awt.Color(0, 0, 0, 0);
            }
            one.setAlpha(Math.max(0, Math.min(100000, fill.getAlpha())) / 100000.0);
            org.apache.poi.sl.usermodel.Insets2D st = fill.getStretch();
            double l = st == null ? 0 : st.left / 100000.0;
            double t = st == null ? 0 : st.top / 100000.0;
            double r = st == null ? 0 : st.right / 100000.0;
            double b = st == null ? 0 : st.bottom / 100000.0;
            Rectangle2D target = new Rectangle2D.Double(bounds.getX() + bounds.getWidth() * l,
                    bounds.getY() + bounds.getHeight() * t, bounds.getWidth() * (1 - l - r),
                    bounds.getHeight() * (1 - t - b));
            org.apache.poi.sl.usermodel.Insets2D cr = fill.getInsets();
            Insets crop = cr == null ? null
                    : new Insets((int) cr.top, (int) cr.left, (int) cr.bottom, (int) cr.right);
            return new ImageFill(one, target, crop);
        }
    }

    /** 늘인 그림 채우기: 도형으로 자른 뒤 그림을 그림 (벡터 출력은 원본 그림 그대로) */
    final class ImageFill implements java.awt.Paint, VectorGraphics2D.CustomFill {
        private final SlideImages img;
        private final Rectangle2D target;
        private final Insets crop;

        ImageFill(SlideImages img, Rectangle2D target, Insets crop) {
            this.img = img;
            this.target = target;
            this.crop = crop;
        }

        /** 벡터 출력: 도형으로 자른 뒤 그림을 늘여 그림 */
        @Override
        public void fill(VectorGraphics2D g, Shape s) {
            Shape old = g.getClip();
            try {
                g.clip(s);
                img.drawImage(g, target, crop);
            } finally {
                g.setClip(old);
            }
        }

        @Override
        public int getTransparency() {
            return TRANSLUCENT;
        }

        /** 래스터 출력용 (화면 그리기 등): 그림을 늘여 칠함 */
        @Override
        public java.awt.PaintContext createContext(java.awt.image.ColorModel cm, java.awt.Rectangle deviceBounds,
                Rectangle2D userBounds, AffineTransform xform, RenderingHints hints) {
            BufferedImage bi = img.getImage();
            if (bi == null) {
                return new java.awt.Color(0, 0, 0, 0).createContext(cm, deviceBounds, userBounds, xform, hints);
            }
            return new java.awt.TexturePaint(bi, target).createContext(cm, deviceBounds, userBounds, xform, hints);
        }
    }

    /** 불투명 그림 → JPEG (품질 0.92). 실패하면 null */
    static byte[] jpeg(BufferedImage img) {
        javax.imageio.ImageWriter w = null;
        try {
            Iterator<javax.imageio.ImageWriter> it = ImageIO.getImageWritersByFormatName("jpeg");
            if (!it.hasNext()) {
                return null;
            }
            w = it.next();
            javax.imageio.ImageWriteParam p = w.getDefaultWriteParam();
            p.setCompressionMode(javax.imageio.ImageWriteParam.MODE_EXPLICIT);
            p.setCompressionQuality(0.92f);
            java.io.ByteArrayOutputStream bos = new java.io.ByteArrayOutputStream();
            try (javax.imageio.stream.ImageOutputStream out = ImageIO.createImageOutputStream(bos)) {
                w.setOutput(out);
                w.write(null, new javax.imageio.IIOImage(img, null, null), p);
            }
            return bos.toByteArray();
        } catch (IOException | RuntimeException e) {
            return null;
        } finally {
            if (w != null) {
                w.dispose();
            }
        }
    }

    /** 그림 효과 (a:blip의 자식 요소) */
    static final class Effects {
        double alpha = 1;
        double bright;
        double contrast;
        boolean gray;
        double biLevel = -1;
        int clrFrom = -1;
        int clrToAlpha = 0;

        boolean changesPixels() {
            return bright != 0 || contrast != 0 || gray || biLevel >= 0 || clrFrom >= 0;
        }

        /** 투명한 부분이 생기지 않으면 불투명 그림으로 */
        private boolean opaqueResult(BufferedImage src) {
            return clrFrom < 0 && !src.getColorModel().hasAlpha();
        }

        /** 밝기: 각 채널에 더함 (PowerPoint 결과로 확인: +20% → +51), 대비: (v-0.5)×k+0.5 */
        BufferedImage apply(BufferedImage src) {
            int w = src.getWidth();
            int h = src.getHeight();
            BufferedImage out = new BufferedImage(w, h,
                    opaqueResult(src) ? BufferedImage.TYPE_INT_RGB : BufferedImage.TYPE_INT_ARGB);
            double k = contrast > 0 ? 1 / Math.max(0.0001, 1 - contrast) : 1 + contrast;
            int[] row = new int[w];
            for (int y = 0; y < h; y++) {
                src.getRGB(0, y, w, 1, row, 0, w);
                for (int x = 0; x < w; x++) {
                    int p = row[x];
                    int a = (p >>> 24) & 0xFF;
                    int r = (p >> 16) & 0xFF;
                    int g = (p >> 8) & 0xFF;
                    int b = p & 0xFF;
                    if (clrFrom >= 0 && Math.abs(r - ((clrFrom >> 16) & 0xFF)) <= 2
                            && Math.abs(g - ((clrFrom >> 8) & 0xFF)) <= 2 && Math.abs(b - (clrFrom & 0xFF)) <= 2) {
                        a = a * clrToAlpha / 255;
                    }
                    if (gray || biLevel >= 0) {
                        int l = (int) Math.round(0.299 * r + 0.587 * g + 0.114 * b);
                        if (biLevel >= 0) {
                            l = l / 255.0 >= biLevel ? 255 : 0;
                        }
                        r = l;
                        g = l;
                        b = l;
                    }
                    if (bright != 0 || contrast != 0) {
                        r = adjust(r, k);
                        g = adjust(g, k);
                        b = adjust(b, k);
                    }
                    row[x] = (a << 24) | (r << 16) | (g << 8) | b;
                }
                out.setRGB(0, y, w, 1, row, 0, w);
            }
            return out;
        }

        private int adjust(int v, double k) {
            double d = (v / 255.0 - 0.5) * k + 0.5 + bright;
            return (int) Math.round(Math.max(0, Math.min(1, d)) * 255);
        }

        /** a:blip 자식 요소에서 효과 읽기 (경량 스키마에 없는 요소가 있어 커서로 읽음) */
        static Effects of(org.apache.xmlbeans.XmlObject blip) {
            if (blip == null) {
                return null;
            }
            Effects e = new Effects();
            boolean any = false;
            org.apache.xmlbeans.XmlCursor c = blip.newCursor();
            try {
                if (!c.toFirstChild()) {
                    return null;
                }
                do {
                    String n = c.getName().getLocalPart();
                    if (n.equals("alphaModFix")) {
                        e.alpha = num(c, "amt", 100000) / 100000.0;
                        any = true;
                    } else if (n.equals("lum")) {
                        e.bright = num(c, "bright", 0) / 100000.0;
                        e.contrast = Math.max(-1, Math.min(0.99, num(c, "contrast", 0) / 100000.0));
                        any = true;
                    } else if (n.equals("grayscl")) {
                        e.gray = true;
                        any = true;
                    } else if (n.equals("biLevel")) {
                        e.biLevel = num(c, "thresh", 50000) / 100000.0;
                        any = true;
                    } else if (n.equals("clrChange")) {
                        org.apache.xmlbeans.XmlCursor d = c.newCursor();
                        try {
                            if (d.toChild(new javax.xml.namespace.QName(A, "clrFrom"))
                                    && d.toChild(new javax.xml.namespace.QName(A, "srgbClr"))) {
                                String v = d.getAttributeText(new javax.xml.namespace.QName("val"));
                                if (v != null && v.matches("[0-9A-Fa-f]{6}")) {
                                    e.clrFrom = Integer.parseInt(v, 16);
                                    any = true;
                                }
                            }
                        } finally {
                            d.dispose();
                        }
                        org.apache.xmlbeans.XmlCursor t = c.newCursor();
                        try {
                            e.clrToAlpha = 255;
                            if (t.toChild(new javax.xml.namespace.QName(A, "clrTo")) && t.toFirstChild()
                                    && t.toChild(new javax.xml.namespace.QName(A, "alpha"))) {
                                e.clrToAlpha = (int) Math.round(num(t, "val", 100000) * 255 / 100000.0);
                            } else {
                                e.clrToAlpha = 0;
                            }
                        } finally {
                            t.dispose();
                        }
                    }
                } while (c.toNextSibling());
            } finally {
                c.dispose();
            }
            e.alpha = Math.max(0, Math.min(1, e.alpha));
            e.bright = Math.max(-1, Math.min(1, e.bright));
            return any ? e : null;
        }

        private static final String A = "http://schemas.openxmlformats.org/drawingml/2006/main";

        /** 속성 숫자 (1/1000 % 등 원래 단위, 없으면 기본값) */
        private static double num(org.apache.xmlbeans.XmlCursor c, String attr, double def) {
            String v = c.getAttributeText(new javax.xml.namespace.QName(attr));
            if (v == null) {
                return def;
            }
            try {
                return Double.parseDouble(v.trim());
            } catch (NumberFormatException ex) {
                return def;
            }
        }
    }

    /** 앞부분 바이트로 그림 형식 판단 (확장자·내용 형식은 믿지 않음) */
    public static String kind(byte[] b) {
        if (b.length >= 8 && (b[0] & 0xFF) == 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G') {
            return "png";
        }
        if (b.length >= 3 && (b[0] & 0xFF) == 0xFF && (b[1] & 0xFF) == 0xD8 && (b[2] & 0xFF) == 0xFF) {
            return "jpeg";
        }
        if (b.length >= 6 && b[0] == 'G' && b[1] == 'I' && b[2] == 'F') {
            return "gif";
        }
        if (b.length >= 2 && b[0] == 'B' && b[1] == 'M') {
            return "bmp";
        }
        if (b.length >= 4 && ((b[0] == 'I' && b[1] == 'I' && b[2] == 42) || (b[0] == 'M' && b[1] == 'M' && b[3] == 42))) {
            return "tiff";
        }
        if (b.length >= 44 && b[0] == 1 && b[1] == 0 && b[2] == 0 && b[3] == 0 && b[40] == ' ' && b[41] == 'E'
                && b[42] == 'M' && b[43] == 'F') {
            return "emf";
        }
        if (b.length >= 4 && (((b[0] & 0xFF) == 0xD7 && (b[1] & 0xFF) == 0xCD && (b[2] & 0xFF) == 0xC6
                && (b[3] & 0xFF) == 0x9A) || ((b[0] == 1 || b[0] == 2) && b[1] == 0 && b[2] == 9 && b[3] == 0))) {
            return "wmf";
        }
        return null;
    }

    /** 그림 머리글만 읽어 크기 확인 */
    public static int[] dimensions(byte[] b) {
        try (ImageInputStream in = ImageIO.createImageInputStream(new ByteArrayInputStream(b))) {
            if (in == null) {
                return null;
            }
            Iterator<ImageReader> readers = ImageIO.getImageReaders(in);
            if (!readers.hasNext()) {
                return null;
            }
            ImageReader r = readers.next();
            try {
                r.setInput(in, true, true);
                return new int[] {r.getWidth(0), r.getHeight(0)};
            } finally {
                r.dispose();
            }
        } catch (IOException | RuntimeException e) {
            return null;
        }
    }
}
