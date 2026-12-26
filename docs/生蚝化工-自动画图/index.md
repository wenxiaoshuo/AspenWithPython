# 生蚝化工-自动画图

!!! tip "新专栏：把图片直接变成 Aspen bkp"
    本专栏收录 **生蚝化工-自动画图** 的原理、使用方法和在线工具。
    不用安装 Python，也不用先打开 Aspen，上传一张图片就能在浏览器里生成 `.bkp` 文件。

## 在线生成 bkp

<div align="center" style="margin: 26px 0;">
  <a href="generator/" target="_blank" style="display:inline-block;padding:14px 28px;border-radius:999px;background:#e8732e;color:#fff;font-weight:800;text-decoration:none;font-size:18px;">
    上传图片，直接生成 bkp →
  </a>
  <p style="margin-top:10px;color:#66788a;font-size:13px;">纯浏览器处理 · 图片不上传 · 生成后立即下载 .bkp</p>
</div>

![生蚝化工-自动画图在线生成器](images/online-generator.png)

## 它是什么

**生蚝化工-自动画图** 是一个把图片转成 Aspen Plus 流程图的趣味工具：

1. 在浏览器里读取上传的图片；
2. 提取黑白线稿；
3. 把线稿细化成 1 像素骨架；
4. 用最远点采样把线稿均匀铺成 N 个点；
5. 把坐标写进 2000/3000 模块的 bkp 模板。

生成的 bkp 用 Aspen Plus 打开后，原本的线稿就会变成一排排 HEATER 模块。

![Aspen 中的自动画图效果](images/aspen-result.png)

## 支持什么

| 功能 | 说明 |
| :--- | :--- |
| 图片输入 | 支持拖拽或选择 JPG、PNG、WebP、GIF、BMP |
| 自动提线 | 根据图片类型切换细边缘、照片边缘、手绘稿局部黑帽、黑白取反 |
| 骨架采样 | Zhang-Suen 细化 + 最远点采样，N 可以是 30、500、2000、3000 |
| 模板选择 | N 不超过 2000 用 2000 模板，超过 2000 自动用 3000 模板 |
| 在线改写 | 浏览器内解压内嵌模板，改写 `PFSVData` 后直接下载 bkp |
| 隐私 | 图片不传到服务器，整个工具不需要后端 |

## 三步使用

1. 打开 [在线生成 bkp](generator/)；
2. 上传图片，先用 **30 点** 看线稿和红点预览；
3. 轮廓没问题后选 **2000** 或 **3000**，点“生成并下载 bkp”。

下载的文件名类似：

```text
anime-example_3000点_3000模板.bkp
```

直接用 Aspen Plus 打开这个 bkp，就能看到模块排成的图案。

## 为什么改 bkp 就能移动模块

Aspen 的 PFD 图形数据保存在 bkp 的 `PFSVData` 段里，每个模块的记录大致是这样：

```text
BLOCK
ID: H01
Version: 1
ICON: "HEATER"
At -1.021500 9.264200
```

其中 `At x y` 就是模块在流程图上的中心坐标。在线工具只改这些坐标，并处理：

- 替换前 N 个模块的 `At x y`；
- 清除让 Aspen 自动重排的 `Unplaced`；
- 更新视图范围 `SIZE`；
- 把模板里多余的模块移到画布外；
- 不动 `Version`、`ICON` 和模型本体。

更完整的算法与文件结构见 [原理说明](原理说明.md)。

## 使用边界

这个工具的目标是 **课堂演示、科普和把 Aspen 玩出花**。模板里的模块是 HEATER，主要用来摆图，不应当把它当作真实工艺计算流程。

实际化工流程仍然需要根据物性方法、反应动力学、压力拓扑、分离任务和收敛条件单独建模。

---

## 交流群

<div align="center" style="margin: 20px 0;">
  <img src="images/aspmata_qr.png" width="230" alt="AspMat 交流群二维码">
  <p><strong>AspMat 交流群</strong> · <strong>1087789652</strong></p>
</div>

公众号：**MrsJone的破站**
