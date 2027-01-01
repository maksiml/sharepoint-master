namespace SharePointMaster.Core.Documents;

/// <summary>Scripts run in Word for the web's editor frame.</summary>
internal static class DocumentScripts
{
    /// <summary>The status bar: page count, word count and Word's mode (Viewing, Editing).</summary>
    public const string Status = """
        () => {
          let pages = null, words = null;
          for (const e of document.querySelectorAll('[role=status], [id*=StatusBar] *')) {
            const t = (e.innerText || '').trim();
            let m = t.match(/^Page \d+ of ([\d,]+)$/);
            if (m) pages = +m[1].replace(/,/g, '');
            m = t.match(/^([\d,]+) words?$/);
            if (m) words = +m[1].replace(/,/g, '');
          }
          const mode = document.querySelector('[aria-label^="Mode Menu"]')?.getAttribute('aria-label') ?? '';
          const v = document.querySelector('#WACViewPanel');
          return { pages, words, mode: (mode.match(/;(\w+) Selected/) || [])[1] ?? null,
                   rendered: document.querySelectorAll('#PagesContainer .Page').length,
                   scrollTop: v ? v.scrollTop : -1, scrollHeight: v ? v.scrollHeight : -1, clientHeight: v ? v.clientHeight : -1 };
        }
        """;

    /// <summary>Scrolls the document by most of a screen; returns the new position.</summary>
    public const string Scroll = """
        (fraction) => { const v = document.querySelector('#WACViewPanel'); if (!v) return -1;
          v.scrollTop = Math.min(v.scrollTop + v.clientHeight * fraction, v.scrollHeight); return v.scrollTop; }
        """;

    /// <summary>
    /// How far Word has filled in the pages on screen: characters of text, and paragraph shells it
    /// has laid out but not filled yet (no runs, no paragraph mark). Cheap enough to poll.
    /// </summary>
    public const string VisibleFill = """
        () => {
          const view = document.querySelector('#WACViewPanel')?.getBoundingClientRect();
          let chars = 0, shells = 0, pages = 0;
          for (const page of document.querySelectorAll('#PagesContainer .Page')) {
            const box = page.getBoundingClientRect();
            if (view && (box.bottom <= view.top || box.top >= view.bottom)) continue;
            pages++;
            for (const p of page.querySelectorAll('.PageContent p.ParagraphTextContent, .PageContent p.Paragraph')) {
              if (p.closest('.Header, .Footer, .HeaderContent, .FooterContent')) continue;
              if (!p.querySelector('.TextRun, .EOP, .WACImageContainer')) { shells++; continue; }
              chars += (p.textContent || '').replace(/\s+/g, '').length;
            }
          }
          return { pages, chars, shells };
        }
        """;

    public const string ScrollToPage = """
        (label) => { const p = [...document.querySelectorAll('#PagesContainer .Page')].find(e => e.getAttribute('aria-label') === label);
          if (!p) return false; p.scrollIntoView({ block: 'start' }); return true; }
        """;

    /// <summary>
    /// The HTML of every page Word has filled in, without the canvases and editing handles.
    /// Pictures that are cropped or turned are rendered as they appear, at the image's own
    /// resolution, so the saved file shows what the page shows.
    /// </summary>
    public const string Pages = """
        async () => {
          const cache = (window.__spmRendered ??= new Map());
          const load = src => new Promise((ok, fail) => { const i = new Image(); i.onload = () => ok(i); i.onerror = fail; i.src = src; });
          async function render(svg, image) {
            const href = image.getAttribute('href') || image.getAttribute('xlink:href');
            const natural = await load(href);
            const scale = Math.max(1, natural.naturalWidth / parseFloat(image.getAttribute('width') || natural.naturalWidth));
            // The picture's frame is its clip path; the viewBox can be larger (a turned picture).
            const vb = frame(svg) ?? svg.viewBox.baseVal;
            const w = Math.round(vb.width * scale), h = Math.round(vb.height * scale);
            const clone = svg.cloneNode(true);
            clone.setAttribute('viewBox', `${vb.x} ${vb.y} ${vb.width} ${vb.height}`);
            clone.setAttribute('width', w); clone.setAttribute('height', h);
            clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
            clone.removeAttribute('style');
            const xml = new XMLSerializer().serializeToString(clone);
            const picture = await load('data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(xml))));
            const canvas = document.createElement('canvas');
            canvas.width = w; canvas.height = h;
            const g = canvas.getContext('2d');
            const jpeg = href.startsWith('data:image/jpeg');
            if (jpeg) { g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); }
            g.drawImage(picture, 0, 0, w, h);
            return canvas.toDataURL(jpeg ? 'image/jpeg' : 'image/png', 0.92);
          }
          function frame(svg) {
            try {
              const group = svg.querySelector('g[clip-path]');
              const path = svg.querySelector('clipPath path');
              if (!group || !path) return null;
              const n = (path.getAttribute('d').match(/-?\d+(\.\d+)?(e-?\d+)?/gi) || []).map(Number);
              if (n.length < 4) return null;
              // From the clipped group's coordinates to the viewBox's (the svg's CTM includes the viewBox).
              const m = svg.getScreenCTM().inverse().multiply(group.getScreenCTM());
              const xs = [], ys = [];
              for (let i = 0; i + 1 < n.length; i += 2) {
                const p = new DOMPoint(n[i], n[i + 1]).matrixTransform(m);
                xs.push(p.x);
                ys.push(p.y);
              }
              const x = Math.min(...xs), y = Math.min(...ys);
              const width = Math.max(...xs) - x, height = Math.max(...ys) - y;
              return width > 1 && height > 1 ? { x, y, width, height } : null;
            } catch { return null; }
          }
          function shownDifferently(svg, image) {
            const t = image.getAttribute('transform') || '';
            if (/rotate|scale|matrix|skew/.test(t)) return true;
            const x = parseFloat(image.getAttribute('x') || '0'), y = parseFloat(image.getAttribute('y') || '0');
            if (Math.abs(x) > 0.5 || Math.abs(y) > 0.5) return true;
            const vb = svg.viewBox.baseVal;
            return parseFloat(image.getAttribute('width')) > vb.width + 2 || parseFloat(image.getAttribute('height')) > vb.height + 2;
          }
          const pages = [], rendered = [];
          // Only pages on screen: Word empties pages gradually as they scroll away, and a page
          // caught half-emptied must not replace the complete copy taken while it was in view.
          const view = document.querySelector('#WACViewPanel')?.getBoundingClientRect();
          for (const page of document.querySelectorAll('#PagesContainer .Page')) {
            const label = page.getAttribute('aria-label');
            const content = page.querySelector('.PageContent');
            if (!label || !content || !content.querySelector('p, table, .WACImageContainer')) continue;
            const box = page.getBoundingClientRect();
            if (view && (box.bottom <= view.top || box.top >= view.bottom)) continue;
            const pictures = [...content.querySelectorAll('.WACImageContainer')]
              .filter(c => !c.closest('.Header, .Footer, .HeaderContent, .FooterContent'));
            for (let i = 0; i < pictures.length; i++) {
              const svg = pictures[i].querySelector('svg'), image = svg?.querySelector('image');
              if (!svg || !image || !shownDifferently(svg, image)) continue;
              const key = label + '#' + i + '#' + (image.getAttribute('href') || '').length;
              try {
                if (!cache.has(key)) cache.set(key, await render(svg, image));
                rendered.push({ label, index: i + 1, dataUrl: cache.get(key) });
              } catch { }
            }
            const clone = page.cloneNode(true);
            clone.querySelectorAll('canvas, .caretForCanvas, .HighlightsContainer, .TableInsertRowGapBlank, .TableColumnResizeHandle, '
              + '.TableCellTopBorderHandle, .TableCellLeftBorderHandle, .RowGrabber, .ColumnGrabber, .SelectTableHandle, '
              + '.WordExpandCollapseIndicatorContainer, .PageElementHintMargin, .HintContainer').forEach(e => e.remove());
            pages.push({ label, html: clone.outerHTML });
          }
          return { pages, rendered };
        }
        """;

    /// <summary>The note panel: which note it shows, of how many, and that note's paragraphs.</summary>
    public const string NotePanel = """
        () => {
          const overlay = document.querySelector('#FootnoteEndnoteControlOverlay');
          const editor = document.querySelector('#WACViewPanel_FootnoteEndnoteEditControl');
          const next = document.querySelector('#FootnoteEndnoteNextButton');
          return {
            visible: !!overlay && getComputedStyle(overlay).display !== 'none' && overlay.getBoundingClientRect().height > 0,
            current: +(document.querySelector('#FootnoteEndnoteActionBarCurrentCount')?.innerText || 0),
            total: +(document.querySelector('#FootnoteEndnoteActionBarTotalCount')?.innerText || 0),
            nextDisabled: !next || next.getAttribute('aria-disabled') === 'true',
            html: editor ? [...editor.querySelectorAll('p')].map(p => p.outerHTML).join('') : '',
          };
        }
        """;

    /// <summary>The comment cards in view, with each post's label and HTML.</summary>
    public const string CommentCards = """
        () => {
          const list = document.querySelector('#CommentsListScrollView');
          const count = (document.querySelector('#CommentPane-panel, #TaskPaneContentCommentPane')?.innerText.match(/(\d+) items?/) || [])[1];
          const cards = [...document.querySelectorAll('[role=treeitem][id^=cardRoot]')].map(card => ({
            id: card.id,
            label: card.getAttribute('aria-label') || '',
            more: [...card.querySelectorAll('button, [role=button], span, div')].some(e => e.children.length === 0 && /^\d+ more repl/.test((e.innerText || '').trim())),
            posts: [...card.querySelectorAll('[role=comment]')].map((post, i) => {
              // The first post's author and time are in the card's header; a reply has its own.
              const stamp = post.querySelector('[id^=postTimeStamp]')
                ?? post.parentElement?.closest('[role=treeitem], [role=group]')?.querySelector(`[id^=postTimeStamp_${post.id.replace(/^postRoot_/, '')}]`)
                ?? (i === 0 ? card.querySelector('[id^=postTimeStamp]') : null);
              return {
                label: post.getAttribute('aria-label') || '',
                author: stamp?.previousElementSibling?.innerText?.trim() ?? '',
                when: stamp?.innerText?.trim() ?? '',
                html: post.querySelector('[id^=postEditor_]')?.innerHTML ?? '',
              };
            }),
          }));
          return { cards, count: count ? +count : null, scrollTop: list ? list.scrollTop : -1,
                   end: list ? list.scrollTop + list.clientHeight >= list.scrollHeight - 2 : true };
        }
        """;

    /// <summary>Whether the comments pane is showing.</summary>
    public const string CommentsPaneOpen = """
        () => { const v = document.querySelector('#CommentsListScrollView'); return !!v && v.getClientRects().length > 0; }
        """;

    public const string ScrollComments = """
        (top) => { const v = document.querySelector('#CommentsListScrollView'); if (!v) return -1;
          v.scrollTop = top === null ? v.scrollTop + v.clientHeight * 0.7 : top; return v.scrollTop; }
        """;
}
