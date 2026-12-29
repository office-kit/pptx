import type { SlideTransition, TransitionEffect, TransitionOptions } from '@office-kit/pptx';

// What the library must write for each entry of the reference desktop app's (Mac, 16) Transitions gallery, in its
// order and wording (English and Japanese). Effects added in the reference desktop app's 2010 release and later
// are written as the reference desktop app writes them: p14 / p15 / p159 elements inside an
// mc:AlternateContent with a fade fallback. Each tile's element, attributes
// and duration are the ones the reference desktop app (Mac, 16.113) saved for it (the captures
// are test/fixtures/native/transitions).

/** What choosing a gallery tile or an Effect Options item writes. */
export type TransitionChoice = Pick<
  TransitionOptions,
  | 'effect'
  | 'direction'
  | 'orientation'
  | 'spokes'
  | 'thruBlack'
  | 'pattern'
  | 'isContent'
  | 'isInverted'
  | 'hasBounce'
  | 'preset'
  | 'invertX'
  | 'morphOption'
>;

export interface TransitionTile {
  readonly key: string;
  readonly en: string;
  readonly ja: string;
  /**
   * What the tile writes: the reference desktop app's default option for the effect, with
   * only the attributes the reference desktop app writes for it.
   */
  readonly choice: TransitionChoice;
  /**
   * The Duration the reference desktop app fills in when the effect is chosen, in
   * milliseconds. The reference desktop app keeps one per effect rather than per speed.
   */
  readonly durationMs: number;
}

const tile = (
  en: string,
  ja: string,
  durationMs: number,
  choice: TransitionChoice,
): TransitionTile => ({ key: en, en, ja, choice, durationMs });

/** Duration shown, and written by a Duration edit, while a slide has no transition. */
export const NO_TRANSITION_DURATION_MS = 2000;

type TransitionSpeed = NonNullable<SlideTransition['speed']>;
const SPEED_MS: Readonly<Record<TransitionSpeed, number>> = { fast: 500, med: 750, slow: 1000 };

/**
 * The speed a transition runs at: without `spd`, the schema default `fast`
 * (ECMA-376 pml.xsd, CT_SlideTransition).
 */
export const transitionSpeed = (transition: SlideTransition): TransitionSpeed =>
  transition.speed ?? 'fast';

/**
 * The duration shown for a slide's transition: its p14:dur, or
 * else its speed's own duration.
 */
export const shownDurationMs = (transition: SlideTransition | null): number =>
  transition === null
    ? NO_TRANSITION_DURATION_MS
    : (transition.durationMs ?? SPEED_MS[transitionSpeed(transition)]);

export const TRANSITION_TILES: readonly TransitionTile[] = [
  tile('None', 'なし', NO_TRANSITION_DURATION_MS, { effect: 'none' }),
  tile('Morph', '変形', 2000, { effect: 'morph', morphOption: 'byObject' }),
  tile('Fade', 'フェード', 700, { effect: 'fade' }),
  tile('Push', 'プッシュ', 1000, { effect: 'push', direction: 'u' }),
  tile('Wipe', 'ワイプ', 1000, { effect: 'wipe' }),
  tile('Split', 'スプリット', 1500, { effect: 'split', orientation: 'vert' }),
  tile('Reveal', '出現', 3400, { effect: 'reveal' }),
  tile('Cut', 'カット', 100, { effect: 'cut' }),
  tile('Random Bars', 'ランダムストライプ', 1000, { effect: 'randomBar', direction: 'vert' }),
  tile('Shape', '図形', 800, { effect: 'circle' }),
  tile('Uncover', 'アンカバー', 750, { effect: 'pull' }),
  tile('Cover', 'カバー', 1000, { effect: 'cover' }),
  tile('Flash', 'フラッシュ', 1000, { effect: 'flash' }),
  tile('Fall Over', 'フォール オーバー', 2000, { effect: 'prstTrans', preset: 'fallOver' }),
  tile('Drape', '垂れ幕', 2000, { effect: 'prstTrans', preset: 'drape' }),
  tile('Curtains', 'カーテン', 6000, { effect: 'prstTrans', preset: 'curtains' }),
  tile('Wind', '風', 2000, { effect: 'prstTrans', preset: 'wind' }),
  tile('Prestige', 'プレステージ', 2000, { effect: 'prstTrans', preset: 'prestige' }),
  tile('Fracture', '破砕', 2000, { effect: 'prstTrans', preset: 'fracture' }),
  tile('Crush', 'クシャクシャ', 2000, { effect: 'prstTrans', preset: 'crush' }),
  tile('Peel Off', 'ピール オフ', 1250, { effect: 'prstTrans', preset: 'peelOff' }),
  tile('Page Curl', 'ページ カール', 1250, { effect: 'prstTrans', preset: 'pageCurlDouble' }),
  tile('Airplane', '飛行機', 1250, { effect: 'prstTrans', preset: 'airplane' }),
  tile('Origami', '折り紙', 3250, { effect: 'prstTrans', preset: 'origami' }),
  tile('Dissolve', 'ディゾルブ', 1200, { effect: 'dissolve' }),
  tile('Checkerboard', 'チェッカーボード', 2500, { effect: 'checker' }),
  tile('Blinds', 'ブラインド', 1600, { effect: 'blinds', direction: 'vert' }),
  tile('Clock', '時計', 1000, { effect: 'wheel', spokes: 1 }),
  tile('Ripple', 'さざ波', 1400, { effect: 'ripple' }),
  tile('Honeycomb', 'ハチの巣', 4400, { effect: 'honeycomb' }),
  tile('Glitter', 'キラキラ', 3900, { effect: 'glitter', pattern: 'hexagon' }),
  tile('Vortex', '渦巻き', 4000, { effect: 'vortex', direction: 'r' }),
  tile('Shred', '細分', 3000, { effect: 'shred' }),
  tile('Switch', '切り替え', 1250, { effect: 'switch', direction: 'r' }),
  tile('Flip', 'フリップ', 1250, { effect: 'flip', direction: 'r' }),
  tile('Gallery', 'ギャラリー', 1600, { effect: 'gallery', direction: 'l' }),
  tile('Cube', 'キューブ', 1200, { effect: 'prism' }),
  tile('Doors', '扉', 1400, { effect: 'doors', direction: 'vert' }),
  tile('Box', 'ボックス', 1600, { effect: 'prism', isInverted: true }),
  tile('Comb', 'コーム', 1000, { effect: 'comb' }),
  tile('Zoom', 'ズーム', 900, { effect: 'warp', direction: 'in' }),
  tile('Random', 'ランダム', 1500, { effect: 'random' }),
  tile('Pan', 'パン', 1300, { effect: 'pan', direction: 'u' }),
  tile('Ferris Wheel', '観覧車', 2000, { effect: 'ferris', direction: 'l' }),
  tile('Conveyor', 'コンベヤ', 1600, { effect: 'conveyor', direction: 'l' }),
  tile('Rotate', '回転', 2000, { effect: 'prism', isContent: true }),
  tile('Window', '窓', 1500, { effect: 'window', direction: 'vert' }),
  tile('Orbit', 'オービット', 1600, { effect: 'prism', isContent: true, isInverted: true }),
  tile('Fly Through', 'フライスルー', 800, { effect: 'flythrough' }),
];
