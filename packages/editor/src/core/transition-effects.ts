import type { SlideTransition } from '@office-kit/pptx';

type TransitionSpeed = NonNullable<SlideTransition['speed']>;

/**
 * The speed a transition runs at: without `spd`, the schema default `fast`
 * (ECMA-376 pml.xsd, CT_SlideTransition).
 */
export const transitionSpeed = (transition: SlideTransition): TransitionSpeed =>
  transition.speed ?? 'fast';
