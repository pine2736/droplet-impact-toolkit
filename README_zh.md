<h1 align="center">液滴撞击数据处理工具箱</h1>

<p align="center">从高速摄影和力信号，到无量纲结果图</p>

<p align="center">
  <a href="#四个步骤">四个步骤</a> · <a href="#试一试">试一试</a> · <a href="#物理量定义">物理量定义</a> · <a href="README.md">English</a>
</p>

<p align="center"><img src="docs/demo.gif" width="880" alt="在真实窗口里依次完成四步：量直径、抠液滴、读力信号、无量纲比较"></p>

液滴撞上平板时，平板会受到两次力的峰值：一次在落下时，一次在回弹时。这个工具箱覆盖从原始记录到最终结果的全过程。它是我做本科毕业设计（非牛顿液滴撞击）时写的：每个工况都要重复几次，每次都有一段高速影像和一条力信号，手工处理又慢又难以复查。

本页图片全部来自 [`examples/`](examples/make_demo.py) 生成的合成数据，不是实验测量结果。

## 四个步骤

### 1. 量直径

<p align="center"><img src="docs/diameter.png" width="760" alt="测量液滴直径的窗口"></p>

用针头外径定比例尺。点一个按钮，程序就按轮廓以亚像素精度量出针头和液滴的两个轴；轮廓不清楚时，也可以每条线点两下手动量。在合成图像上，自动测得的直径与真值相差不到 1%。

### 2. 抠液滴

<p align="center"><img src="docs/cutout.png" width="640" alt="并排的六个液滴抠图"></p>

去掉背景和针头，保留液滴中间的亮窗，存成透明 PNG；还能把一段过程排成时间序列图，直接用于论文插图。方法是阈值分割加边缘透明度估计，要求背光均匀，不需要训练好的模型。

### 3. 读力信号

<p align="center"><img src="docs/force.png" width="820" alt="逐条检查力信号的窗口"></p>

扣除撞击前的基线，滤波，找到接触时刻，再取两个峰。可以先整个文件夹批量处理，再逐条检查：任何一个点都能用鼠标改，或按单个采样点微调。结果汇总到一张 Excel 表。

### 4. 无量纲比较

<p align="center"><img src="docs/scaling.png" width="760" alt="浏览器里的双对数图"></p>

表中任意两个量都可以作图，自动给出均值和误差棒。如果事后发现密度、表面张力或直径填错了，在页面上改掉，所有无量纲量随之更新，不必重新处理原始信号。作图数据可以下载成 Origin 能直接打开的格式。

## 试一试

```bash
pip install -e .
python examples/make_demo.py demo                       # 生成合成图像和力信号

python -m droplet diameter demo/images                  # 1. 量直径
python -m droplet cutout demo/images/water_0.6 --strip strip.png --every 4   # 2. 抠图
python -m droplet peaks demo/force -o summary.xlsx      # 3. 批量处理
python -m droplet force demo/force                      #    逐条检查
python -m droplet plot summary.xlsx                     # 4. 打开 http://127.0.0.1:8050
```

**用自己的数据。** 图像：每个工况一个子文件夹。力信号：两列 CSV（时间 s、电压 V），文件名为 `流体_D0_U0_编号.csv`，*D*<sub>0</sub> 单位 mm，*U*<sub>0</sub> 单位 m/s，例如 `water_2.45_1.3_run1.csv`。流体物性在 [`physics.py`](droplet/physics.py)，传感器标定系数在 [`signal.py`](droplet/signal.py)。

**截止频率怎么选。** 默认是 2 kHz 低通。在这个设置下，任何峰的宽度都不会小于约 0.27 ms；如果第二峰比这更尖，应当调高。

## 物理量定义

| 物理量 | 定义 |
|---|---|
| 等效直径 | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| 韦伯数 | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| 无量纲力 | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| 惯性时间 | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| 毛细时间 | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

`tests/` 用已知答案检验滤波截止频率、接触时刻、峰值、抠图和无量纲换算：`python -m pytest`。
