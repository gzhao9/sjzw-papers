# cluster_all_data.json 数据说明（逆向整理）

> 原文件没有附 README。本说明由脚本全量扫描文件后整理（扫描日期 2026-12-01），若与数据提供方的说法不一致，以提供方为准。

## 1. 文件格式
- 路径：`D:\sjzw\cluster_all_data.json`，大小约 5.4 GB
- 格式：**JSON Lines**，每行是一条时间序列：
  ```json
  {"metric": {"__name__": "...", 标签...}, "values": [...], "timestamps": [毫秒时间戳...]}
  ```
  这是 VictoriaMetrics `/api/v1/export` 接口的导出格式。
- 共 **74,817 条时间序列**，**2.72 亿个数据点**；解析无错误行。

## 2. 时间范围与采样
- 时间：**2026-11-21 00:00 至 2026-11-23 02:29（UTC）**，约 **50.5 小时**；换算成北京时间是 11-21 08:00 至 11-23 10:29
- 采样间隔：大部分为 **60 秒**（54,429 条，主要是 MySQL 表和索引指标），其余为 **10 秒**（20,380 条，主要是主机指标）

## 3. 采集来源
- 采集器：OpenTelemetry Collector Contrib 0.153.0，使用了 hostmetrics、mysql、redis 三类 receiver
- 所有数据属于同一个租户（tenant.id=1）、同一个业务系统（business_system.id 只有一个值）
- 推断：这是**智能运维平台自身所在集群**的监控数据。依据是 MySQL 中的 schema 名称：monitor、monitor_alert、nacos_config、n9e_yundu、sjzw_cmdb_yundu、sjzw_collect_yundu、tenant_yundu 等

## 4. 监控对象
| 对象 | 数量 | 说明 |
|---|---|---|
| 主机 | 17 台 | 16 台麒麟 Kylin V10（x86_64，其中 ICT-7-0xx 共 12 台，vm-xxxx 共 4 台）+ 1 台 Windows 11 桌面机 |
| MySQL | 1 个实例 | 9 个 schema、324 张表、409 个索引 |
| Redis | 1 个实例 | 7.4.0 版本 |

## 5. 指标（共 90 种）
| 类别 | 序列数 | 主要指标 |
|---|---|---|
| MySQL 表与索引 IO | 54,048 | mysql.index.io.wait.count/time、mysql.table.io.wait.count/time（按 schema、表、索引、操作类型细分，**占全部序列的 72%**） |
| 主机 CPU | 11,463 | system.cpu.utilization/time（按核、按状态细分）、load_average、frequency |
| 主机网络 | 3,813 | network.io/packets/errors/dropped/connections（按网卡、方向、TCP 状态细分） |
| 主机磁盘 | 3,330 | disk.io/operations/operation_time/io_time/pending_operations |
| 主机文件系统、内存、分页 | 约 1,700 | filesystem.usage/utilization、memory.usage/utilization、paging.* |
| MySQL 实例级 | 约 300 | 连接数、线程、buffer_pool、慢查询数、行锁、handlers 等 |
| Redis | 约 100 | 内存、客户端、命令数、keyspace 命中与未命中、淘汰、复制等 |

## 6. 缺少的内容（对论文用途影响很大）
- ❌ **没有故障标注**：不知道这 50 小时里哪个时刻、哪台机器、因为什么原因出过故障
- ❌ **没有告警记录**、**没有日志**、**没有调用链**
- ❌ **没有服务拓扑和依赖关系**（只能从主机、MySQL、Redis 三类对象推断）
- ❌ 没有应用层（K8s Pod、业务服务）指标
- ⚠️ 标签中含**内网和外网 IP、主机名**，对外使用前必须脱敏

## 7. 可行用途
1. **正常基线**：作为"无故障时段"的背景数据，用于建立指标画像或异常检测的训练基线；
2. **半合成故障注入**：在真实指标上叠加 CPU 打满、内存泄漏、磁盘 IO 阻塞、慢查询激增等故障模式，自动得到标注（异常检测领域的常用做法，但真实性会被质疑）；
3. **自然异常挖掘**：扫描 50 小时内是否存在明显异常（如负载尖峰、连接数暴涨），再人工确认并标注，作为少量真实案例；
4. **案例研究**：作为论文中"真实环境应用验证"一节的数据。

> 需要问数据提供方：① 这段时间内是否发生过故障或告警（有没有工单、告警记录可以对照）；② 能否导出同时段的告警事件和日志；③ 数据是否允许用于论文，需要怎样脱敏。
