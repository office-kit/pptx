// The menu items the editor shows under its menu button, and the ones whose
// shortcuts it answers, from the native menu-bar capture of the reference desktop app (Mac, 16.113.3)
// (AX read of every menu in the English and Japanese UI, 2026-10-07). Order, separators ('-'), labels and shortcut glyphs are
// the reference desktop app's. 🌐 marks the fn/Globe modifier (AX modifier bit 4).
//
// Left out: the application menu (named after the app: About, Settings, Services,
// Hide, Quit), which belongs to the browser here, and lists that name things
// on the capture machine (Open Recent's documents, the subtitle languages and
// microphones). Japanese items carry the id of their English counterpart, so
// commands bind once; the reference desktop app orders the Japanese Window and Slide Show
// menus differently and has no Rehearse with Coach in Japanese.
//
// The one deliberate departure: items whose label names the product (its
// Add-ins and Help items) carry neutral labels and ids, because the editor
// must not show a third-party trademark as its own UI.

export interface NativeMenuItem {
  readonly id: string;
  readonly label: string;
  readonly shortcut?: string;
  readonly children?: readonly NativeMenuEntry[];
}
export type NativeMenuEntry = NativeMenuItem | '-';
export interface NativeMenu {
  readonly id: string;
  readonly label: string;
  readonly items: readonly NativeMenuEntry[];
}

export const NATIVE_MENUBAR: {
  readonly en: readonly NativeMenu[];
  readonly ja: readonly NativeMenu[];
} = {
  en: [
    {
      id: 'file',
      label: 'File',
      items: [
        { id: 'file/new-presentation', label: 'New Presentation', shortcut: '⌘N' },
        { id: 'file/new-from-template', label: 'New from Template...', shortcut: '⇧⌘P' },
        { id: 'file/open', label: 'Open...', shortcut: '⌘O' },
        {
          id: 'file/open-recent',
          label: 'Open Recent',
          children: [{ id: 'file/open-recent/more', label: 'More...', shortcut: '⇧⌘O' }],
        },
        '-',
        { id: 'file/close', label: 'Close', shortcut: '⌘W' },
        { id: 'file/save', label: 'Save', shortcut: '⌘S' },
        { id: 'file/save-as', label: 'Save As...', shortcut: '⇧⌘S' },
        '-',
        { id: 'file/compress-pictures', label: 'Compress Pictures...' },
        '-',
        { id: 'file/page-setup', label: 'Page Setup...' },
        { id: 'file/print', label: 'Print...', shortcut: '⌘P' },
        '-',
        { id: 'file/properties', label: 'Properties' },
      ],
    },
    {
      id: 'edit',
      label: 'Edit',
      items: [
        { id: 'edit/undo', label: 'Undo Paragraph Style', shortcut: '⌘Z' },
        { id: 'edit/repeat', label: 'Repeat Preview', shortcut: '⌘Y' },
        '-',
        { id: 'edit/cut', label: 'Cut', shortcut: '⌘X' },
        { id: 'edit/copy', label: 'Copy', shortcut: '⌘C' },
        '-',
        { id: 'edit/paste', label: 'Paste', shortcut: '⌘V' },
        { id: 'edit/paste-special', label: 'Paste Special...', shortcut: '⌃⌘V' },
        {
          id: 'edit/paste-and-match-formatting',
          label: 'Paste and Match Formatting',
          shortcut: '⌥⇧⌘V',
        },
        '-',
        { id: 'edit/select-all', label: 'Select All', shortcut: '⌘A' },
        { id: 'edit/duplicate', label: 'Duplicate', shortcut: '⌘D' },
        '-',
        {
          id: 'edit/find',
          label: 'Find',
          children: [
            { id: 'edit/find/find', label: 'Find...', shortcut: '⌘F' },
            { id: 'edit/find/find-next', label: 'Find Next', shortcut: '⌘G' },
            { id: 'edit/find/find-previous', label: 'Find Previous', shortcut: '⇧⌘G' },
            { id: 'edit/find/advanced-find', label: 'Advanced Find...', shortcut: '⌃F' },
            '-',
            { id: 'edit/find/replace', label: 'Replace...', shortcut: '⌃H' },
          ],
        },
        '-',
        { id: 'edit/toggle-drawing', label: 'Toggle Drawing', shortcut: '⌃⌘Z' },
      ],
    },
    {
      id: 'view',
      label: 'View',
      items: [
        { id: 'view/normal', label: 'Normal', shortcut: '⌘1' },
        { id: 'view/slide-sorter', label: 'Slide Sorter', shortcut: '⌘2' },
        { id: 'view/notes-page', label: 'Notes Page', shortcut: '⌘3' },
        { id: 'view/outline-view', label: 'Outline View', shortcut: '⌘4' },
        { id: 'view/reading-view', label: 'Reading View', shortcut: '⌘5' },
        { id: 'view/presenter-view', label: 'Presenter View', shortcut: '⌥↩' },
        { id: 'view/slide-show', label: 'Slide Show', shortcut: '⇧⌘↩' },
        '-',
        { id: 'view/show-slides', label: 'Show Slides', shortcut: '⌃⇧⇥' },
        '-',
        {
          id: 'view/master',
          label: 'Master',
          children: [
            { id: 'view/master/slide-master', label: 'Slide Master', shortcut: '⌥⌘1' },
            { id: 'view/master/handout-master', label: 'Handout Master', shortcut: '⌥⌘2' },
            { id: 'view/master/notes-master', label: 'Notes Master', shortcut: '⌥⌘3' },
          ],
        },
        '-',
        { id: 'view/ribbon', label: 'Ribbon', shortcut: '⌥⌘R' },
        '-',
        {
          id: 'view/grid-and-guides',
          label: 'Grid and Guides',
          children: [
            { id: 'view/grid-and-guides/guides', label: 'Guides', shortcut: '⌃⌥⌘G' },
            { id: 'view/grid-and-guides/gridlines', label: 'Gridlines', shortcut: '⌘^' },
          ],
        },
        {
          id: 'view/zoom',
          label: 'Zoom',
          children: [
            { id: 'view/zoom/fit-to-window', label: 'Fit to Window', shortcut: '⌥⌘O' },
            { id: 'view/zoom/zoom-in', label: 'Zoom In', shortcut: '⌘+' },
            { id: 'view/zoom/zoom-out', label: 'Zoom Out', shortcut: '⌘-' },
          ],
        },
        { id: 'view/enter-full-screen', label: 'Enter Full Screen', shortcut: '🌐F' },
      ],
    },
    {
      id: 'insert',
      label: 'Insert',
      items: [
        { id: 'insert/new-slide', label: 'New Slide', shortcut: '⇧⌘N' },
        { id: 'insert/duplicate-slide', label: 'Duplicate Slide', shortcut: '⇧⌘D' },
        '-',
        { id: 'insert/comment', label: 'Comment', shortcut: '⇧⌘M' },
        '-',
        { id: 'insert/hyperlink', label: 'Hyperlink...', shortcut: '⌘K' },
      ],
    },
    {
      id: 'format',
      label: 'Format',
      items: [
        { id: 'format/font', label: 'Font...', shortcut: '⌘T' },
        { id: 'format/paragraph', label: 'Paragraph...', shortcut: '⌥⌘M' },
        '-',
        {
          id: 'format/alignment',
          label: 'Alignment',
          children: [
            { id: 'format/alignment/align-left', label: 'Align Left', shortcut: '⌘L' },
            { id: 'format/alignment/center', label: 'Center', shortcut: '⌘E' },
            { id: 'format/alignment/align-right', label: 'Align Right', shortcut: '⌘R' },
          ],
        },
        '-',
        { id: 'format/pick-up-object-style', label: 'Pick Up Object Style', shortcut: '⇧⌘C' },
        { id: 'format/apply-object-style', label: 'Apply Object Style', shortcut: '⇧⌘V' },
        { id: 'format/animation-painter', label: 'Animation Painter', shortcut: '⌥⇧⌘C' },
        '-',
        { id: 'format/slide-background', label: 'Slide Background...', shortcut: '⇧⌘2' },
        '-',
        { id: 'format/crop', label: 'Crop', shortcut: '⇧C' },
        '-',
        { id: 'format/format-object', label: 'Format Object...', shortcut: '⇧⌘1' },
      ],
    },
    {
      id: 'arrange',
      label: 'Arrange',
      items: [
        { id: 'arrange/bring-to-front', label: 'Bring to Front', shortcut: '⇧⌘F' },
        { id: 'arrange/send-to-back', label: 'Send to Back', shortcut: '⇧⌘B' },
        { id: 'arrange/bring-forward', label: 'Bring Forward', shortcut: '⌥⇧⌘F' },
        { id: 'arrange/send-backward', label: 'Send Backward', shortcut: '⌥⇧⌘B' },
        '-',
        { id: 'arrange/group', label: 'Group', shortcut: '⌥⌘G' },
        { id: 'arrange/ungroup', label: 'Ungroup', shortcut: '⌥⇧⌘G' },
        { id: 'arrange/regroup', label: 'Regroup', shortcut: '⌥⌘J' },
        '-',
        { id: 'arrange/selection-pane', label: 'Selection Pane...', shortcut: '⌥⌘U' },
      ],
    },
    {
      id: 'tools',
      label: 'Tools',
      items: [{ id: 'tools/thesaurus', label: 'Thesaurus...', shortcut: '⌃⌥⌘R' }],
    },
    {
      id: 'slide-show',
      label: 'Slide Show',
      items: [
        { id: 'slide-show/play-from-start', label: 'Play from Start', shortcut: '⇧⌘↩' },
        {
          id: 'slide-show/play-from-current-slide',
          label: 'Play from Current Slide',
          shortcut: '⌘↩',
        },
        '-',
        { id: 'slide-show/presenter-view', label: 'Presenter View', shortcut: '⌥↩' },
        '-',
        { id: 'slide-show/set-up-show', label: 'Set Up Show...' },
      ],
    },
    {
      id: 'window',
      label: 'Window',
      items: [{ id: 'window/minimize', label: 'Minimize', shortcut: '⌘M' }],
    },
    {
      id: 'help',
      label: 'Help',
      items: [
        { id: 'help/editor-help', label: 'Editor Help', shortcut: '⌘?' },
        '-',
        { id: 'help/feedback', label: 'Feedback' },
      ],
    },
  ],
  ja: [
    {
      id: 'file',
      label: 'ファイル',
      items: [
        { id: 'file/new-presentation', label: '新規作成', shortcut: '⌘N' },
        { id: 'file/new-from-template', label: 'テンプレートから新規作成...', shortcut: '⇧⌘P' },
        { id: 'file/open', label: '開く...', shortcut: '⌘O' },
        {
          id: 'file/open-recent',
          label: '最近使ったファイル',
          children: [{ id: 'file/open-recent/more', label: 'その他...', shortcut: '⇧⌘O' }],
        },
        '-',
        { id: 'file/close', label: '閉じる', shortcut: '⌘W' },
        { id: 'file/save', label: '保存', shortcut: '⌘S' },
        { id: 'file/save-as', label: '名前を付けて保存...', shortcut: '⇧⌘S' },
        '-',
        { id: 'file/compress-pictures', label: '図の圧縮...' },
        '-',
        { id: 'file/page-setup', label: 'ページ設定...' },
        { id: 'file/print', label: 'プリント...', shortcut: '⌘P' },
        '-',
        { id: 'file/properties', label: 'プロパティ' },
      ],
    },
    {
      id: 'edit',
      label: '編集',
      items: [
        { id: 'edit/undo', label: '元に戻す 図の挿入', shortcut: '⌘Z' },
        { id: 'edit/repeat', label: '繰り返しできません', shortcut: '⌘Y' },
        '-',
        { id: 'edit/cut', label: 'カット', shortcut: '⌘X' },
        { id: 'edit/copy', label: 'コピー', shortcut: '⌘C' },
        '-',
        { id: 'edit/paste', label: 'ペースト', shortcut: '⌘V' },
        { id: 'edit/paste-special', label: '形式を選択してペースト...', shortcut: '⌃⌘V' },
        {
          id: 'edit/paste-and-match-formatting',
          label: 'ペーストしてスタイルを合わせる',
          shortcut: '⌥⇧⌘V',
        },
        '-',
        { id: 'edit/select-all', label: 'すべてを選択', shortcut: '⌘A' },
        { id: 'edit/duplicate', label: '複製', shortcut: '⌘D' },
        '-',
        {
          id: 'edit/find',
          label: '検索',
          children: [
            { id: 'edit/find/find', label: '検索...', shortcut: '⌘F' },
            { id: 'edit/find/find-next', label: '次を検索', shortcut: '⌘G' },
            { id: 'edit/find/find-previous', label: '前を検索', shortcut: '⇧⌘G' },
            { id: 'edit/find/advanced-find', label: '高度な検索...', shortcut: '⌃F' },
            '-',
            { id: 'edit/find/replace', label: '置換...', shortcut: '⌃H' },
          ],
        },
        '-',
        { id: 'edit/toggle-drawing', label: '描画の切り替え', shortcut: '⌃⌘Z' },
      ],
    },
    {
      id: 'view',
      label: '表示',
      items: [
        { id: 'view/normal', label: '標準', shortcut: '⌘1' },
        { id: 'view/slide-sorter', label: 'スライド一覧', shortcut: '⌘2' },
        { id: 'view/notes-page', label: 'ノート', shortcut: '⌘3' },
        { id: 'view/outline-view', label: 'アウトライン表示', shortcut: '⌘4' },
        { id: 'view/reading-view', label: '閲覧表示', shortcut: '⌘5' },
        { id: 'view/presenter-view', label: '発表者ツール', shortcut: '⌥↩' },
        { id: 'view/slide-show', label: 'スライド ショー', shortcut: '⇧⌘↩' },
        '-',
        { id: 'view/show-slides', label: 'アウトラインの表示', shortcut: '⌃⇧⇥' },
        '-',
        {
          id: 'view/master',
          label: 'マスター',
          children: [
            { id: 'view/master/slide-master', label: 'スライド マスター', shortcut: '⌥⌘1' },
            { id: 'view/master/handout-master', label: '配布資料マスター', shortcut: '⌥⌘2' },
            { id: 'view/master/notes-master', label: 'ノート マスター', shortcut: '⌥⌘3' },
          ],
        },
        '-',
        { id: 'view/ribbon', label: 'リボン', shortcut: '⌥⌘R' },
        '-',
        {
          id: 'view/grid-and-guides',
          label: 'グリッドとガイド',
          children: [
            { id: 'view/grid-and-guides/guides', label: 'ガイド', shortcut: '⌃⌥⌘G' },
            { id: 'view/grid-and-guides/gridlines', label: 'グリッド線', shortcut: '⌘^' },
          ],
        },
        {
          id: 'view/zoom',
          label: 'ズーム',
          children: [
            { id: 'view/zoom/fit-to-window', label: 'ウインドウに合わせる', shortcut: '⌥⌘O' },
            { id: 'view/zoom/zoom-in', label: 'ズーム イン', shortcut: '⌘+' },
            { id: 'view/zoom/zoom-out', label: 'ズーム アウト', shortcut: '⌘-' },
          ],
        },
        { id: 'view/enter-full-screen', label: '全画面表示', shortcut: '🌐F' },
      ],
    },
    {
      id: 'insert',
      label: '挿入',
      items: [
        { id: 'insert/new-slide', label: '新しいスライド', shortcut: '⇧⌘N' },
        { id: 'insert/duplicate-slide', label: 'スライドの複製', shortcut: '⇧⌘D' },
        '-',
        { id: 'insert/comment', label: 'コメント', shortcut: '⇧⌘M' },
        '-',
        { id: 'insert/hyperlink', label: 'ハイパーリンク...', shortcut: '⌘K' },
      ],
    },
    {
      id: 'format',
      label: 'フォーマット',
      items: [
        { id: 'format/font', label: 'フォント...', shortcut: '⌘T' },
        { id: 'format/paragraph', label: '段落...', shortcut: '⌥⌘M' },
        '-',
        {
          id: 'format/alignment',
          label: '配置',
          children: [
            { id: 'format/alignment/align-left', label: '左揃え', shortcut: '⌘L' },
            { id: 'format/alignment/center', label: '中央揃え', shortcut: '⌘E' },
            { id: 'format/alignment/align-right', label: '右揃え', shortcut: '⌘R' },
          ],
        },
        '-',
        {
          id: 'format/pick-up-object-style',
          label: 'オブジェクト スタイルのコピー',
          shortcut: '⌥⌘C',
        },
        { id: 'format/apply-object-style', label: 'オブジェクト スタイルの適用', shortcut: '⇧⌘V' },
        {
          id: 'format/animation-painter',
          label: 'アニメーションのコピー/貼り付け',
          shortcut: '⌥⇧⌘C',
        },
        '-',
        { id: 'format/slide-background', label: 'スライドの背景...', shortcut: '⇧⌘2' },
        '-',
        { id: 'format/crop', label: 'トリミング', shortcut: '⇧C' },
        '-',
        { id: 'format/format-object', label: 'オブジェクトの書式設定...', shortcut: '⇧⌘1' },
      ],
    },
    {
      id: 'arrange',
      label: '配置',
      items: [
        { id: 'arrange/bring-to-front', label: '最前面へ移動', shortcut: '⇧⌘F' },
        { id: 'arrange/send-to-back', label: '最背面へ移動', shortcut: '⇧⌘B' },
        { id: 'arrange/bring-forward', label: '前面へ移動', shortcut: '⌥⇧⌘F' },
        { id: 'arrange/send-backward', label: '背面へ移動', shortcut: '⌥⇧⌘B' },
        '-',
        { id: 'arrange/group', label: 'グループ化', shortcut: '⌥⌘G' },
        { id: 'arrange/ungroup', label: 'グループ解除', shortcut: '⌥⇧⌘G' },
        { id: 'arrange/regroup', label: '再グループ化', shortcut: '⌥⌘J' },
        '-',
        { id: 'arrange/selection-pane', label: '選択ウインドウ...', shortcut: '⌥⌘U' },
      ],
    },
    {
      id: 'tools',
      label: 'ツール',
      items: [{ id: 'tools/thesaurus', label: '類義語辞典...', shortcut: '⌃⌥⌘R' }],
    },
    {
      id: 'slide-show',
      label: 'スライド ショー',
      items: [
        { id: 'slide-show/play-from-start', label: '最初から再生', shortcut: '⇧⌘↩' },
        {
          id: 'slide-show/play-from-current-slide',
          label: '現在のスライドから再生',
          shortcut: '⌘↩',
        },
        '-',
        { id: 'slide-show/presenter-view', label: '発表者ツール', shortcut: '⌥↩' },
        '-',
        { id: 'slide-show/set-up-show', label: 'スライド ショーの設定...' },
      ],
    },
    {
      id: 'window',
      label: 'ウィンドウ',
      items: [{ id: 'window/minimize', label: 'しまう', shortcut: '⌘M' }],
    },
    {
      id: 'help',
      label: 'ヘルプ',
      items: [
        { id: 'help/editor-help', label: 'エディター ヘルプ', shortcut: '⌘?' },
        '-',
        { id: 'help/feedback', label: 'フィードバック' },
      ],
    },
  ],
};
