import { defineConfig } from 'astro/config'
import starlight from '@astrojs/starlight'
import shiki from './src/grammar.mjs'

export default defineConfig({
  site: 'https://ks250206.github.io',
  base: process.env.SHIKI_BASE || '/',
  trailingSlash: 'always',
  integrations: [
    starlight({
      title: 'Jimu',
      description: 'XLSX の読み取りとセル更新・PPTX のスライド作成・DOCX の報告書生成を行う Shiki ライブラリ Jimu（事務）の公式ガイド',
      locales: { root: { label: '日本語', lang: 'ja' } },
      favicon: '/mark.svg',
      logo: { src: './public/mark.svg', alt: '' },
      social: [{ icon: 'github', label: 'GitHub', href: 'https://github.com/ks250206/jimu' }],
      customCss: ['./src/styles/theme.css'],
      expressiveCode: { shiki: { langs: [shiki] } },
      sidebar: [
        {
          label: 'ガイド',
          items: [
            'guide/start',
            'guide/xlsx',
            'guide/pptx',
            'guide/docx',
            'guide/editor',
          ],
        },
        {
          label: 'リファレンス',
          items: ['reference/api'],
        },
      ],
    }),
  ],
})
