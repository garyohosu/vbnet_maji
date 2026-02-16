# VB.NETが社内標準？ マジで言ってるの？

TIOBE Index 2026年2月のプログラミング言語人気ランキングデータを基に、VB.NETを社内標準にすることの問題点をグラレコ風にまとめた5枚スライドのプレゼンテーション。

## スライド構成

1. **タイトル** - VB.NETが社内標準？マジで言ってるの？
2. **ランキング** - 2026年2月 TIOBE Index TOP10（VB.NETは7位）
3. **比較** - VB.NET vs C# vs Python
4. **危険な未来** - サポート切れ・人材枯渇・技術的負債
5. **結論** - せめてC#に移行しよう（段階的移行プラン）

## 生成方法

```bash
npm install pptxgenjs react react-dom react-icons sharp
node create_grareco.js
```

`vbnet_grareco.pptx` が生成されます。

## データ出典

- TIOBE Index 2026年2月
- PYPL Index 2026年
- C# は TIOBE の 2025年 Language of the Year を受賞
