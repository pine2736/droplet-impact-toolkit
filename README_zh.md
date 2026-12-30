<h1 align="center">液滴撞击数据处理工具箱</h1>

<p align="center">高速影像和力信号，在一个窗口里处理完</p>

<p align="center">
  <a href="#四个步骤">四个步骤</a> · <a href="#试一试">试一试</a> · <a href="#物理量定义">物理量定义</a> · <a href="README.md">English</a>
</p>

<p align="center"><img src="docs/demo.gif" width="880" alt="液滴落下、铺展、射流，旁边同步画出平板受力，影像经过两个峰时依次标出"></p>

液滴撞上平板，会推它两次：落下时一次，回缩并喷出射流时又一次。这个工具把影像和力曲线并排放在一起，从原始记录一直处理到无量纲结果。它来自我做本科毕业设计（非牛顿液滴撞击）时写的脚本，当时每个工况都要重复几次，每次都有一段影像和一条力信号。

本页图片用的是 [`examples/`](examples/) 生成的合成数据，不是实验结果：力信号是加了噪声的脉冲，影像由手工给定的轮廓做光线追踪得到。

## 四个步骤

**1. 量直径。** 用针头定比例尺，按轮廓量出接触前每一帧的两个轴。轮廓不清楚时，点两下就能自己画线。在合成影像上，直径误差在 0.5% 以内。

<p align="center"><img src="docs/size.png" width="820" alt="第一步：液滴的两个轴、平均直径，以及两轴随时间的变化"></p>

**2. 抠液滴。** 去掉背景和针头，保留液滴中间的亮窗。可以存成单张透明 PNG，也可以把整个过程排成一张图，直接放进论文。用的是阈值分割加边缘透明度，没有训练模型，所以背光要均匀。

<p align="center"><img src="docs/cutout.png" width="820" alt="第二步：一次撞击从落下到弹起的十五张抠图"></p>

**3. 读力信号。** 就是最上面的动图。自动扣基线、滤波，找到接触时刻和两个峰。这三个点都能用鼠标改，也能按单个采样点微调。

**4. 比较。** 所有实验画成无量纲形式，带均值和误差棒。密度、表面张力或直径填错了，在表里改掉，图会跟着变。作图数据可以存成 Origin 直接能打开的格式。

<p align="center"><img src="docs/compare.png" width="820" alt="第四步：三种流体的第二峰随韦伯数的变化，以及对应的力曲线"></p>

## 试一试

```bash
pip install -e .
python examples/make_demo.py demo     # 生成合成影像和力信号，不到一分钟
python -m droplet app demo
```

空格播放，方向键逐帧，Ctrl+滚轮缩放。第 2、3 步也可以不开窗口，直接处理整个文件夹：

```bash
python -m droplet cutout demo/images/water_0.6 --strip strip.png --every 6
python -m droplet peaks demo/force -o summary.xlsx
```

**用自己的数据**，按 `demo` 的样子放进一个文件夹：

- `images/`：每段影像一个子文件夹，命名为 `流体_U0`，例如 `water_0.6`，就会和同一工况的力信号一起显示。
- `force/`：两列 CSV（时间 s、电压 V），命名为 `流体_D0_U0_编号.csv`，例如 `water_2.45_0.6_run1.csv`，*D*<sub>0</sub> 单位 mm，*U*<sub>0</sub> 单位 m/s。

流体物性在 [`physics.py`](droplet/physics.py)，传感器标定系数在 [`signal.py`](droplet/signal.py)。低通默认 2 kHz，此时任何峰都不会窄于约 0.27 ms；如果第二峰更尖，应当调高。

## 物理量定义

| 物理量 | 定义 |
|---|---|
| 等效直径 | *D*<sub>0</sub> = (*D*<sub>h</sub>² *D*<sub>v</sub>)<sup>1/3</sup> |
| 韦伯数 | *We* = *ρU*<sub>0</sub>²*D*<sub>0</sub> / *σ* |
| 无量纲力 | *F*\* = *F* / (*ρU*<sub>0</sub>²*D*<sub>0</sub>²) |
| 惯性时间 | *τ*<sub>ρ</sub> = *D*<sub>0</sub> / *U*<sub>0</sub> |
| 毛细时间 | *τ*<sub>γ</sub> = (*ρD*<sub>0</sub>³ / *σ*)<sup>1/2</sup> |

`python -m pytest` 会把测量结果和生成合成数据时用的真值逐项核对。
