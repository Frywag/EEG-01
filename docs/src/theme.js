'use strict';
// 配色与字体：HTML、PNG 图、Word 共用同一套取值

const light = {
  bg: '#F3F5F8',
  surface: '#FFFFFF',
  'surface-2': '#ECF0F4',
  'fig-bg': '#FFFFFF',
  ink: '#16202B',
  muted: '#566475',
  line: '#D5DCE4',
  'line-strong': '#94A3B4',
  edge: '#5B6979',
  accent: '#1D58A6',
  'accent-soft': '#E1EAF7',
  'on-accent': '#FFFFFF',
  improve: '#0A7A60',
  'improve-soft': '#DEF2EA',
  crit: '#B3302A',
  'crit-soft': '#FAE5E2',
  warn: '#98600E',
  'warn-soft': '#F7ECD8',
};

const dark = {
  bg: '#0D1218',
  surface: '#141B24',
  'surface-2': '#1B2430',
  'fig-bg': '#141B24',
  ink: '#E2E8EF',
  muted: '#97A4B3',
  line: '#2A3542',
  'line-strong': '#52606F',
  edge: '#8996A5',
  accent: '#7DA9EE',
  'accent-soft': '#1A2A41',
  'on-accent': '#0D1218',
  improve: '#4FC7A3',
  'improve-soft': '#102E27',
  crit: '#F1786D',
  'crit-soft': '#3A1D1B',
  warn: '#E2AB55',
  'warn-soft': '#33270F',
};

const fonts = {
  display: '"Noto Serif SC","Songti SC","STSong","SimSun",serif',
  body: '"Noto Sans SC","PingFang SC","Microsoft YaHei","WenQuanYi Zen Hei",sans-serif',
  mono: '"IBM Plex Mono","SFMono-Regular",Consolas,"Liberation Mono",monospace',
};

const GOOGLE_FONTS =
  'https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@400;500;700&family=Noto+Serif+SC:wght@600;700&family=IBM+Plex+Mono:wght@500&display=swap';

const vars = (t) => Object.entries(t).map(([k, v]) => `--${k}:${v};`).join('');

module.exports = { light, dark, fonts, GOOGLE_FONTS, vars };
