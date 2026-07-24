# 3DGame

独立的福彩3D解析与Excel导出项目（`.xlsx`）。

## 功能
- 抓取新浪福彩3D开奖结果页面
- 解析期号、奖号、和值、百/十/个位号码
- 计算并导出：
  - 百位加十位
  - 百位减十位（大减小）
  - 百位加个位
  - 百位减个位（大减小）
  - 十位加个位
  - 十位减个位（大减小）

## 运行
```bash
cd 3DGame
javac -d src src/com/test/study/arithmetic/Lotto3DExcelExporter.java
java -cp src com.test.study.arithmetic.Lotto3DExcelExporter lotto_3d_result.xlsx
```

生成文件：`lotto_3d_result.xlsx`

如果要更新 `src` 目录下已有的 Excel，可以显式传入路径：
```bash
java -cp src com.test.study.arithmetic.Lotto3DExcelExporter src/lotto_3d_result.xlsx
java -cp src com.test.study.arithmetic.PaiLie5 src/pailie5_result.xlsx
```
