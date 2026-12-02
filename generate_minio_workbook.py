#!/usr/bin/env python3
"""Generate MinIO monitoring workbook in the repository root.

Usage:
  python -m pip install openpyxl
  python generate_minio_workbook.py

Metric names marked for verification vary by MinIO release/configuration. Validate
against the Prometheus endpoints enabled by your deployment before alerting.
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "MinIO监控指标与告警.xlsx"

metric_headers = [
    "指标名称", "运维对象", "指标编码/PromQL", "指标类型", "指标分类",
    "指标分级", "是否是生死指标", "采集频率", "采集方式", "说明/版本注意事项",
]
metrics = [
    ["集群健康状态", "MinIO集群", "minio_cluster_health_status（需按版本核验）", "Gauge", "可用性", "P0", "是", "30秒", "Prometheus抓取MinIO集群指标", "以当前版本实际暴露指标及健康值定义为准"],
    ["集群离线节点数", "MinIO集群", "minio_cluster_nodes_offline_total（需按版本核验）", "Gauge", "可用性", "P0", "是", "30秒", "Prometheus抓取MinIO集群指标", "确认指标是否按集群或实例聚合，避免重复计数"],
    ["集群离线磁盘数", "MinIO集群", "minio_cluster_drive_offline_total（需按版本核验）", "Gauge", "可用性", "P0", "是", "30秒", "Prometheus抓取MinIO集群指标", "结合擦除集仲裁及数据冗余判断影响"],
    ["擦除集健康状态", "MinIO集群/擦除集", "minio_cluster_erasure_set_health（候选，需核验）", "Gauge", "可用性", "P0", "是", "30秒", "Prometheus抓取集群指标", "仅在实际暴露该指标时使用"],
    ["MinIO指标抓取状态", "MinIO实例", "up{job=~\"minio.*\"}", "Gauge", "可用性", "P0", "是", "30秒", "Prometheus抓取状态", "区分MinIO故障与监控链路故障"],
    ["MinIO进程运行时间", "MinIO节点", "minio_node_process_uptime_seconds（候选，需核验）", "Gauge", "可用性", "P2", "否", "60秒", "Prometheus抓取节点指标", "指标名依版本而异"],
    ["可用容量使用率", "MinIO集群", "100 * minio_cluster_capacity_usable_used_bytes / minio_cluster_capacity_usable_total_bytes（名称需核验）", "派生指标", "容量", "P0", "是", "60秒", "采集容量指标并在Prometheus计算", "分子分母须使用同一容量口径"],
    ["可用剩余容量", "MinIO集群", "minio_cluster_capacity_usable_free_bytes（候选，需核验）", "Gauge", "容量", "P1", "是", "60秒", "Prometheus抓取集群指标", "按业务写入速率评估剩余可用天数"],
    ["数据盘使用率", "MinIO节点/磁盘", "100 * (1 - minio_node_drive_free_bytes / minio_node_drive_total_bytes)（候选，需核验）", "派生指标", "容量", "P1", "是", "60秒", "采集磁盘指标并计算", "区分数据盘、系统盘及挂载点"],
    ["Bucket容量使用量", "MinIO Bucket", "minio_bucket_usage_total_bytes（候选，需核验）", "Gauge", "容量", "P2", "否", "5分钟", "启用Bucket指标后由Prometheus抓取", "按Bucket采集时注意高基数"],
    ["Bucket对象数量", "MinIO Bucket", "minio_bucket_usage_object_total（候选，需核验）", "Gauge", "容量", "P2", "否", "5分钟", "启用Bucket指标后由Prometheus抓取", "对象数可能为周期统计值"],
    ["S3请求速率", "MinIO集群/API", "rate(minio_s3_requests_total[5m])（指标名/标签需核验）", "派生指标", "性能", "P2", "否", "30秒", "抓取请求计数器并计算速率", "建议按API或请求类型拆分观察"],
    ["S3处理中请求数", "MinIO集群/API", "minio_s3_requests_inflight_total（候选，需核验）", "Gauge", "性能", "P2", "否", "30秒", "Prometheus抓取请求指标", "结合延迟与错误率判断"],
    ["S3等待请求数", "MinIO集群/API", "minio_s3_requests_waiting_total（候选，需核验）", "Gauge", "性能", "P2", "否", "30秒", "Prometheus抓取请求指标", "确认当前版本是否暴露"],
    ["S3请求P50延迟", "MinIO集群/API", "histogram_quantile(0.50, sum by (le) (rate(minio_s3_requests_duration_seconds_bucket[5m])))（候选）", "派生指标", "性能", "P2", "否", "30秒", "抓取时延直方图并计算分位数", "需存在对应_bucket直方图指标"],
    ["S3请求P95延迟", "MinIO集群/API", "histogram_quantile(0.95, sum by (le) (rate(minio_s3_requests_duration_seconds_bucket[5m])))（候选）", "派生指标", "性能", "P1", "否", "30秒", "抓取时延直方图并计算分位数", "按业务SLO校准阈值"],
    ["S3请求P99延迟", "MinIO集群/API", "histogram_quantile(0.99, sum by (le) (rate(minio_s3_requests_duration_seconds_bucket[5m])))（候选）", "派生指标", "性能", "P1", "否", "30秒", "抓取时延直方图并计算分位数", "需确认样本量，避免低流量误判"],
    ["S3请求5xx错误率", "MinIO集群/API", "100 * rate(minio_s3_requests_5xx_errors_total[5m]) / clamp_min(rate(minio_s3_requests_total[5m]), 1)（名称需核验）", "派生指标", "异常", "P0", "是", "30秒", "抓取计数器并计算错误率", "需按实际标签聚合，低流量场景配置最小请求数"],
    ["S3请求4xx错误率", "MinIO集群/API", "100 * rate(minio_s3_requests_4xx_errors_total[5m]) / clamp_min(rate(minio_s3_requests_total[5m]), 1)（名称需核验）", "派生指标", "异常", "P2", "否", "30秒", "抓取计数器并计算错误率", "通常用于发现鉴权、签名或请求参数问题"],
    ["复制待处理对象数", "MinIO Bucket/复制目标", "minio_bucket_replication_pending_count（候选，启用复制时核验）", "Gauge", "可用性", "P1", "否", "60秒", "启用复制指标后由Prometheus抓取", "结合RPO和目标集群状态设阈值"],
    ["复制失败对象数", "MinIO Bucket/复制目标", "minio_bucket_replication_failed_count（候选，启用复制时核验）", "Gauge", "异常", "P1", "否", "60秒", "启用复制指标后由Prometheus抓取", "确认指标是瞬时值还是累计值"],
    ["节点CPU使用率", "MinIO节点", "100 * (1 - avg by(instance)(rate(node_cpu_seconds_total{mode=\"idle\"}[5m])))", "派生指标", "性能", "P2", "否", "30秒", "Prometheus抓取Node Exporter并计算", "需安装Node Exporter"],
    ["节点内存使用率", "MinIO节点", "100 * (1 - node_memory_MemAvailable_bytes / node_memory_MemTotal_bytes)", "派生指标", "性能", "P2", "否", "30秒", "Prometheus抓取Node Exporter并计算", "需安装Node Exporter"],
    ["节点磁盘可用空间", "MinIO节点/挂载点", "node_filesystem_avail_bytes（过滤MinIO数据盘挂载点）", "Gauge", "容量", "P1", "否", "60秒", "Prometheus抓取Node Exporter", "避免把系统盘空间和MinIO数据容量混为一谈"],
    ["节点网络收发速率", "MinIO节点/网卡", "rate(node_network_receive_bytes_total[5m]) / rate(node_network_transmit_bytes_total[5m])", "派生指标", "性能", "P2", "否", "30秒", "Prometheus抓取Node Exporter并计算", "按业务网卡过滤，监控带宽饱和"],
    ["节点磁盘读写时延/IOPS", "MinIO节点/磁盘", "node_disk_read_time_seconds_total、node_disk_write_time_seconds_total、node_disk_reads_completed_total、node_disk_writes_completed_total", "派生指标", "性能", "P2", "否", "30秒", "Node Exporter磁盘指标计算", "按设备类型、队列及业务基线评估"],
]

alert_headers = [
    "关联指标名称", "告警名称", "告警责任人", "是否通知相关负责人", "是否允许修改",
    "告警阈值/触发条件", "持续时间", "告警内容", "告警级别", "是否有应急预案", "处置建议",
]
alerts = [
    ["MinIO指标抓取状态", "MinIO指标采集中断", "监控值班负责人", "是", "否（审批后修改）", 'up{job=~"minio.*"} == 0', "2分钟", "MinIO指标采集失败，实例={{ $labels.instance }}，请确认服务或监控链路", "P0", "是", "检查MinIO服务、网络、认证配置及Prometheus抓取目标，区分服务故障与监控链路故障"],
    ["集群健康状态", "MinIO集群不健康", "MinIO值班负责人", "是", "否（审批后修改）", "集群健康指标显示不健康（指标名及值定义按版本核验）", "1分钟", "MinIO集群健康状态异常，集群={{ $labels.instance }}，当前值={{ $value }}", "P0", "是", "检查节点、磁盘、网络及服务日志；评估读写影响并按集群故障预案处理"],
    ["集群离线节点数", "MinIO节点离线", "MinIO值班负责人", "是", "否（审批后修改）", "minio_cluster_nodes_offline_total > 0（指标名需核验）", "1分钟", "MinIO存在离线节点，集群={{ $labels.instance }}，离线数={{ $value }}", "P0；确认无服务影响后可降为P1", "是", "检查主机连通性、MinIO进程、节点日志及故障域；评估数据冗余和读写影响"],
    ["集群离线磁盘数", "MinIO磁盘离线", "存储技术负责人", "是", "否（审批后修改）", "minio_cluster_drive_offline_total > 0（指标名需核验）", "2分钟", "MinIO存在离线磁盘，集群={{ $labels.instance }}，离线数={{ $value }}", "P1；影响仲裁或读写时升级P0", "是", "检查磁盘健康、挂载、硬件告警和节点日志；依照修复流程操作，避免直接删除或重建数据"],
    ["擦除集健康状态", "MinIO擦除集健康异常", "存储技术负责人", "是", "否（审批后修改）", "擦除集健康指标显示异常（指标名和值定义按版本核验）", "1分钟", "MinIO擦除集健康异常，集群={{ $labels.instance }}，擦除集={{ $labels.set }}", "P0", "是", "核对对应节点与磁盘状态、读写仲裁能力和日志；立即评估数据保护及服务可用性"],
    ["可用容量使用率", "MinIO容量使用率高", "存储技术负责人", "是", "否（审批后修改）", ">80%告警；>90%严重告警", "5分钟", "MinIO可用容量使用率超过阈值，集群={{ $labels.instance }}，当前值={{ $value }}%", ">80%：P1；>90%：P0", "是", "分析容量增长来源；经确认后清理数据或扩容；核对生命周期与备份策略"],
    ["可用剩余容量", "MinIO剩余容量不足", "存储技术负责人", "是", "否（审批后修改）", "低于业务设定下限，或按增长率预计不足7天", "5分钟", "MinIO剩余可用容量不足，集群={{ $labels.instance }}，剩余={{ $value }}", "P1；预计短期耗尽时升级P0", "是", "结合增长率核对水位，准备扩容或经审批清理数据；确认扩容期间数据保护能力"],
    ["数据盘使用率", "MinIO数据盘使用率高", "存储技术负责人", "是", "否（审批后修改）", ">85%告警；>95%严重告警（需校准容量口径）", "5分钟", "MinIO数据盘使用率过高，节点={{ $labels.instance }}，磁盘={{ $labels.device }}，当前值={{ $value }}%", ">85%：P1；>95%：P0", "是", "核对磁盘指标、挂载点和集群容量口径；排查增长并制定扩容或数据治理方案"],
    ["S3请求5xx错误率", "MinIO S3 5xx错误率高", "MinIO值班负责人", "是", "否（审批后修改）", "5分钟错误率>5%；严重条件>20%且有足够请求样本", "5分钟；严重条件2分钟", "MinIO S3请求5xx错误率升高，集群={{ $labels.instance }}，当前值={{ $value }}%", ">5%：P1；>20%：P0", "是", "查看错误类型、节点磁盘状态、服务端日志及客户端重试；确认影响业务并按预案恢复"],
    ["S3请求4xx错误率", "MinIO S3 4xx错误率异常升高", "MinIO应用支持负责人", "是", "否（审批后修改）", "5分钟4xx错误率>10%且明显高于业务基线", "10分钟", "MinIO S3请求4xx错误率升高，集群={{ $labels.instance }}，当前值={{ $value }}%", "P2；影响业务时升级P1", "是", "按API和客户端分析鉴权失败、签名错误、限流或请求参数问题，并联系业务方"],
    ["S3请求P95延迟", "MinIO S3请求P95延迟高", "MinIO值班负责人", "是", "否（审批后修改）", "P95>1秒告警；>3秒严重（按业务SLO调整）", "5分钟；严重条件2分钟", "MinIO S3请求P95延迟过高，集群={{ $labels.instance }}，当前值={{ $value }}秒", ">1秒：P1；>3秒：P0", "是", "结合请求类型、节点CPU/磁盘时延、网络和客户端位置定位；与错误率及请求量联合分析"],
    ["S3请求P99延迟", "MinIO S3请求P99延迟高", "MinIO值班负责人", "是", "否（审批后修改）", "P99持续超过业务SLO或基线阈值", "5分钟", "MinIO S3请求P99延迟过高，集群={{ $labels.instance }}，当前值={{ $value }}秒", "P1；业务受阻时升级P0", "是", "检查慢请求、热点Bucket、磁盘IO和网络；排除低样本量造成的分位数误报"],
    ["S3请求处理中数量", "MinIO请求持续堆积", "MinIO值班负责人", "是", "否（审批后修改）", "超过压测基线/配置阈值并伴随延迟上升", "5分钟", "MinIO请求持续堆积，集群={{ $labels.instance }}，当前值={{ $value }}", "P1；引发错误或超时时升级P0", "是", "检查流量突增、客户端重试、慢请求、节点负载及网络；必要时按预案限流或扩容"],
    ["S3等待请求数", "MinIO请求等待队列过高", "MinIO值班负责人", "是", "否（审批后修改）", "等待请求数持续高于基线且增长", "5分钟", "MinIO请求等待队列持续偏高，集群={{ $labels.instance }}，当前值={{ $value }}", "P1；影响读写时升级P0", "是", "检查并发量、请求耗时、节点健康和客户端重试，评估服务容量及业务影响"],
    ["复制待处理对象数", "MinIO复制积压", "存储技术负责人", "是", "否（审批后修改）", "待处理对象持续增长或超过业务积压/RPO阈值", "10分钟", "MinIO复制任务持续积压，Bucket={{ $labels.bucket }}，目标={{ $labels.target }}，待处理={{ $value }}", "P1", "是", "检查目标集群、网络带宽、复制规则和失败日志；确认RPO影响并通知业务方"],
    ["复制失败对象数", "MinIO复制失败", "存储技术负责人", "是", "否（审批后修改）", "评估窗口内失败计数持续增加", "5分钟", "MinIO复制出现失败对象，Bucket={{ $labels.bucket }}，目标={{ $labels.target }}，失败数={{ $value }}", "P1；涉及关键数据时升级P0", "是", "检查目标权限、网络、目标容量和复制配置；确认失败对象可否重试及数据一致性"],
    ["节点CPU使用率", "MinIO节点CPU使用率高", "基础设施值班负责人", "是", "否（审批后修改）", ">85%告警；>95%严重告警", "10分钟；严重条件3分钟", "MinIO节点CPU使用率过高，节点={{ $labels.instance }}，当前值={{ $value }}%", ">85%：P2；>95%且影响服务：P1", "是", "检查请求量、进程资源、后台任务和主机负载；结合延迟及错误率判断扩容或流量治理"],
    ["节点内存使用率", "MinIO节点内存压力高", "基础设施值班负责人", "是", "否（审批后修改）", ">90%或可用内存低于主机阈值", "5分钟", "MinIO节点内存压力较高，节点={{ $labels.instance }}，当前值={{ $value }}%", "P1；出现OOM或服务异常时升级P0", "是", "检查进程内存、系统日志及OOM记录；评估扩容，避免无评估重启"],
    ["节点磁盘可用空间", "MinIO节点文件系统空间不足", "基础设施值班负责人", "是", "否（审批后修改）", "非数据盘挂载点可用空间<10%或低于主机阈值", "5分钟", "MinIO节点文件系统可用空间不足，节点={{ $labels.instance }}，挂载点={{ $labels.mountpoint }}", "P1；影响服务时升级P0", "是", "确认挂载点和磁盘类型，清理经确认的日志或临时文件；勿误删MinIO数据目录"],
    ["Bucket容量使用量", "Bucket容量增长异常", "MinIO应用支持负责人", "是", "否（审批后修改）", "增长速率超过业务基线或Bucket配额阈值", "15分钟", "MinIO Bucket容量增长异常，Bucket={{ $labels.bucket }}，当前值={{ $value }}字节", "P2；触及配额或容量水位时升级P1", "是", "定位增长对象和业务来源，核实保留与生命周期策略；确认后执行治理或容量扩展"],
    ["节点网络收发速率", "MinIO节点网络带宽持续饱和", "基础设施值班负责人", "是", "否（审批后修改）", "业务网卡利用率持续超过链路带宽的80%（按接口速率计算）", "10分钟", "MinIO节点网络带宽接近饱和，节点={{ $labels.instance }}，网卡={{ $labels.device }}", "P2；引发超时或错误时升级P1", "是", "核对业务网卡流量、丢包和重传；检查流量突增、网络路径及带宽容量"],
    ["节点磁盘读写时延/IOPS", "MinIO数据盘IO异常", "存储技术负责人", "是", "否（审批后修改）", "磁盘时延/IOPS持续偏离设备及业务基线", "10分钟", "MinIO数据盘IO指标异常，节点={{ $labels.instance }}，设备={{ $labels.device }}", "P2；伴随请求超时或错误时升级P1", "是", "核对设备健康、队列深度、IOPS和节点日志；与请求延迟及错误率关联分析"],
]

wb = Workbook()
ws_metrics = wb.active
ws_metrics.title = "指标"
ws_alerts = wb.create_sheet("告警")

header_fill = PatternFill("solid", fgColor="17365D")
header_font = Font(name="Microsoft YaHei", color="FFFFFF", bold=True, size=10)
body_font = Font(name="Microsoft YaHei", size=10)
thin_gray = Side(style="thin", color="D9E2F3")

for ws, headers, rows, table_name in [
    (ws_metrics, metric_headers, metrics, "MinIOMetrics"),
    (ws_alerts, alert_headers, alerts, "MinIOAlerts"),
]:
    ws.append(headers)
    for row in rows:
        ws.append(row)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 32
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = 52
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    tab = Table(displayName=table_name, ref=ws.dimensions)
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)
    for col_idx in range(1, ws.max_column + 1):
        values = [str(ws.cell(r, col_idx).value or "") for r in range(1, ws.max_row + 1)]
        width = min(max(max(len(v) for v in values) + 2, 14), 48)
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"

wb.save(OUTPUT)
print(f"已生成: {OUTPUT}")
print(f"指标 {len(metrics)} 项；告警 {len(alerts)} 项")
