#!/usr/bin/env python3
"""Generate a MinIO monitoring workbook with verified metric names.

Usage:
  python -m pip install openpyxl
  python generate_minio_workbook.py

Metric names and endpoint groupings are based on MinIO's Prometheus metric
catalog: https://github.com/minio/minio/blob/master/docs/metrics/prometheus/list.md

Always verify the metric catalog against the deployed MinIO release and enabled
metrics. Health-status value semantics and alert thresholds are deployment-specific.
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "MinIO监控指标与告警.xlsx"
SOURCE = "MinIO官方Prometheus指标目录（核对部署版本）"

metric_headers = [
    "指标名称", "运维对象", "指标编码", "指标类型", "指标分类",
    "指标分级", "是否是生死指标", "采集频率", "采集方式", "指标说明/口径",
]
# Rows use names published in MinIO's Prometheus metric catalog. Type is the
# semantic Prometheus type inferred from the documented counter/gauge meaning;
# verify HELP/TYPE metadata from the deployed endpoint.
metric_specs = [
    # Cluster capacity and usage
    ("集群可用剩余容量", "MinIO集群", "minio_cluster_capacity_usable_free_bytes", "Gauge", "容量", "P1", "是", "60秒", "集群端点 /minio/v2/metrics/cluster", "在线集群可用剩余容量，字节"),
    ("集群可用总容量", "MinIO集群", "minio_cluster_capacity_usable_total_bytes", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "在线集群可用总容量，字节"),
    ("集群原始剩余容量", "MinIO集群", "minio_cluster_capacity_raw_free_bytes", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "在线集群原始剩余容量，字节"),
    ("集群原始总容量", "MinIO集群", "minio_cluster_capacity_raw_total_bytes", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "在线集群原始总容量，字节"),
    ("集群对象总数", "MinIO集群", "minio_cluster_usage_object_total", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "集群对象总数"),
    ("集群数据使用量", "MinIO集群", "minio_cluster_usage_total_bytes", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "集群使用量，字节"),
    ("集群版本总数", "MinIO集群", "minio_cluster_usage_version_total", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "对象版本总数，含删除标记"),
    ("集群删除标记数", "MinIO集群", "minio_cluster_usage_deletemarker_total", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "删除标记总数"),
    ("Bucket总数", "MinIO集群", "minio_cluster_bucket_total", "Gauge", "容量", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "集群Bucket总数"),
    # Cluster health and drives
    ("集群健康状态", "MinIO集群", "minio_cluster_health_status", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "官方描述为当前集群健康状态；状态值语义按部署版本核实"),
    ("离线节点数", "MinIO集群", "minio_cluster_nodes_offline_total", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "集群离线MinIO节点总数"),
    ("在线节点数", "MinIO集群", "minio_cluster_nodes_online_total", "Gauge", "可用性", "P1", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "集群在线MinIO节点总数"),
    ("离线磁盘数", "MinIO集群", "minio_cluster_drive_offline_total", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "集群离线磁盘总数"),
    ("在线磁盘数", "MinIO集群", "minio_cluster_drive_online_total", "Gauge", "可用性", "P1", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "集群在线磁盘总数"),
    ("集群磁盘总数", "MinIO集群", "minio_cluster_drive_total", "Gauge", "可用性", "P2", "否", "5分钟", "集群端点 /minio/v2/metrics/cluster", "集群磁盘总数"),
    ("集群写仲裁值", "MinIO集群", "minio_cluster_write_quorum", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "官方描述为所有pool/set的最大写仲裁值；需结合拓扑解释"),
    ("擦除集健康状态", "MinIO擦除集", "minio_cluster_health_erasure_set_status", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "擦除集当前健康状态，状态值按版本核验"),
    ("擦除集在线磁盘数", "MinIO擦除集", "minio_cluster_health_erasure_set_online_drives", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "擦除集中在线磁盘数"),
    ("擦除集修复中磁盘数", "MinIO擦除集", "minio_cluster_health_erasure_set_healing_drives", "Gauge", "可用性", "P1", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "擦除集中正在Healing的磁盘数"),
    ("擦除集读仲裁值", "MinIO擦除集", "minio_cluster_health_erasure_set_read_quorum", "Gauge", "可用性", "P1", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "擦除集读取仲裁值"),
    ("擦除集写仲裁值", "MinIO擦除集", "minio_cluster_health_erasure_set_write_quorum", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "擦除集写入仲裁值"),
    # S3 API
    ("S3请求总数", "MinIO S3 API", "minio_s3_requests_total", "Counter", "性能", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3请求累计数；使用rate/increase计算速率和增量"),
    ("S3当前进入请求数", "MinIO S3 API", "minio_s3_requests_incoming_total", "Gauge/易失值", "性能", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "官方描述为易失的进入请求数量，不应当作累计Counter"),
    ("S3处理中请求数", "MinIO S3 API", "minio_s3_requests_inflight_total", "Gauge", "性能", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "当前处理中S3请求数"),
    ("S3等待请求数", "MinIO S3 API", "minio_s3_requests_waiting_total", "Gauge", "性能", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "等待队列中的S3请求数"),
    ("S3 4xx错误总数", "MinIO S3 API", "minio_s3_requests_4xx_errors_total", "Counter", "异常", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3 4xx错误累计数"),
    ("S3 5xx错误总数", "MinIO S3 API", "minio_s3_requests_5xx_errors_total", "Counter", "异常", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3 5xx错误累计数"),
    ("S3错误总数", "MinIO S3 API", "minio_s3_requests_errors_total", "Counter", "异常", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3 4xx和5xx错误累计数"),
    ("S3客户端取消请求数", "MinIO S3 API", "minio_s3_requests_canceled_total", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "客户端取消请求累计数"),
    ("S3认证拒绝请求数", "MinIO S3 API", "minio_s3_requests_rejected_auth_total", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "认证失败拒绝请求累计数"),
    ("S3无效请求拒绝数", "MinIO S3 API", "minio_s3_requests_rejected_invalid_total", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "无效S3请求拒绝累计数"),
    ("S3非法Header拒绝数", "MinIO S3 API", "minio_s3_requests_rejected_header_total", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "非法Header请求拒绝累计数"),
    ("S3时间戳拒绝数", "MinIO S3 API", "minio_s3_requests_rejected_timestamp_total", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "非法时间戳请求拒绝累计数"),
    ("S3首字节时间分布", "MinIO S3 API", "minio_s3_requests_ttfb_seconds_distribution", "Distribution", "性能", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "请求首字节耗时分布；Prometheus暴露形式需查看实际样本，不假定为经典Histogram"),
    ("S3接收流量", "MinIO S3 API", "minio_s3_traffic_received_bytes", "Counter", "性能", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3接收字节累计值"),
    ("S3发送流量", "MinIO S3 API", "minio_s3_traffic_sent_bytes", "Counter", "性能", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "S3发送字节累计值"),
    # Bucket usage, requests, replication
    ("Bucket使用量", "MinIO Bucket", "minio_bucket_usage_total_bytes", "Gauge", "容量", "P2", "否", "5分钟", "Bucket端点 /minio/v2/metrics/bucket", "单Bucket已使用字节数"),
    ("Bucket配额", "MinIO Bucket", "minio_bucket_quota_total_bytes", "Gauge", "容量", "P2", "否", "5分钟", "Bucket端点 /minio/v2/metrics/bucket", "Bucket配置的总配额字节数；未配置时需处理缺失样本"),
    ("Bucket对象数", "MinIO Bucket", "minio_bucket_usage_object_total", "Gauge", "容量", "P2", "否", "5分钟", "Bucket端点 /minio/v2/metrics/bucket", "单Bucket对象数量"),
    ("Bucket版本数", "MinIO Bucket", "minio_bucket_usage_version_total", "Gauge", "容量", "P2", "否", "5分钟", "Bucket端点 /minio/v2/metrics/bucket", "单Bucket版本数量，含删除标记"),
    ("Bucket删除标记数", "MinIO Bucket", "minio_bucket_usage_deletemarker_total", "Gauge", "容量", "P2", "否", "5分钟", "Bucket端点 /minio/v2/metrics/bucket", "单Bucket删除标记数"),
    ("Bucket请求总数", "MinIO Bucket", "minio_bucket_requests_total", "Counter", "性能", "P2", "否", "30秒", "Bucket端点 /minio/v2/metrics/bucket", "按bucket标签拆分的S3请求累计数"),
    ("Bucket 5xx错误数", "MinIO Bucket", "minio_bucket_requests_5xx_errors_total", "Counter", "异常", "P1", "否", "30秒", "Bucket端点 /minio/v2/metrics/bucket", "按Bucket统计的5xx错误累计数"),
    ("Bucket 4xx错误数", "MinIO Bucket", "minio_bucket_requests_4xx_errors_total", "Counter", "异常", "P2", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "按Bucket统计的4xx错误累计数"),
    ("Bucket处理中请求数", "MinIO Bucket", "minio_bucket_requests_inflight_total", "Gauge", "性能", "P2", "否", "30秒", "Bucket端点 /minio/v2/metrics/bucket", "按Bucket统计的处理中请求数"),
    ("Bucket请求首字节时间分布", "MinIO Bucket", "minio_bucket_requests_ttfb_seconds_distribution", "Distribution", "性能", "P2", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "按Bucket统计请求TTFB分布，实际暴露形式请核验"),
    ("Bucket复制近一分钟失败对象数", "MinIO Bucket/复制", "minio_bucket_replication_last_minute_failed_count", "Gauge/窗口统计", "异常", "P1", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "最近完整一分钟复制失败对象数"),
    ("Bucket复制近一小时失败对象数", "MinIO Bucket/复制", "minio_bucket_replication_last_hour_failed_count", "Gauge/窗口统计", "异常", "P1", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "最近完整一小时复制失败对象数"),
    ("Bucket复制累计失败对象数", "MinIO Bucket/复制", "minio_bucket_replication_total_failed_count", "Counter", "异常", "P1", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "MinIO进程启动以来复制失败累计对象数"),
    ("Bucket复制延迟", "MinIO Bucket/复制", "minio_bucket_replication_latency_ms", "Gauge", "性能", "P1", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "复制延迟，毫秒"),
    ("Bucket复制发送对象数", "MinIO Bucket/复制", "minio_bucket_replication_sent_count", "Counter", "性能", "P2", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "复制到目标Bucket的对象累计数"),
    ("Bucket复制凭证错误数", "MinIO Bucket/复制", "minio_bucket_replication_credential_errors", "Counter", "异常", "P1", "否", "60秒", "Bucket端点 /minio/v2/metrics/bucket", "复制凭证错误累计数"),
    # Cluster and node replication (availability depends on site replication)
    ("复制链路在线状态", "MinIO节点/复制", "minio_node_replication_link_online", "Gauge", "可用性", "P1", "否", "60秒", "节点复制指标（站点复制场景）", "1在线、0离线；仅适用于对应复制部署"),
    ("复制链路当前延迟", "MinIO节点/复制", "minio_node_replication_current_link_latency_ms", "Gauge", "性能", "P2", "否", "60秒", "节点复制指标（站点复制场景）", "当前复制链路延迟，毫秒"),
    ("复制积压对象数", "MinIO节点/复制", "minio_node_replication_recent_backlog_count", "Gauge/窗口统计", "性能", "P1", "否", "60秒", "节点复制指标（站点复制场景）", "最近5分钟复制积压对象数"),
    ("复制队列近一分钟对象数", "MinIO节点/复制", "minio_node_replication_last_minute_queued_count", "Gauge/窗口统计", "性能", "P2", "否", "60秒", "节点复制指标（站点复制场景）", "最近完整一分钟进入复制队列的对象数"),
    ("复制传输速率", "MinIO节点/复制", "minio_node_replication_current_transfer_rate", "Gauge", "性能", "P2", "否", "60秒", "节点复制指标（站点复制场景）", "当前复制传输速率，字节/秒"),
    # Healing, drive, process, IAM, KMS, ILM and notification
    ("Healing失败对象数", "MinIO自愈", "minio_heal_objects_errors_total", "Gauge/运行统计", "异常", "P1", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "当前自愈扫描中失败对象数"),
    ("Healing已修复对象数", "MinIO自愈", "minio_heal_objects_heal_total", "Gauge/运行统计", "可用性", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "当前自愈过程中已修复对象数"),
    ("磁盘超时错误数", "MinIO节点/磁盘", "minio_node_drive_errors_timeout", "Counter", "异常", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "节点磁盘超时错误数"),
    ("磁盘IO错误数", "MinIO节点/磁盘", "minio_node_drive_errors_ioerror", "Counter", "异常", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "节点磁盘IO错误数"),
    ("磁盘可用空间", "MinIO节点/磁盘", "minio_node_drive_free_bytes", "Gauge", "容量", "P1", "是", "60秒", "集群端点 /minio/v2/metrics/cluster", "节点磁盘可用空间，字节"),
    ("磁盘已用空间", "MinIO节点/磁盘", "minio_node_drive_used_bytes", "Gauge", "容量", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "节点磁盘已用空间，字节"),
    ("磁盘延迟", "MinIO节点/磁盘", "minio_node_drive_latency_us", "Gauge", "性能", "P1", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "磁盘API最近一分钟平均延迟，微秒"),
    ("磁盘等待IO数", "MinIO节点/磁盘", "minio_node_drive_io_waiting", "Gauge", "性能", "P2", "否", "30秒", "集群端点 /minio/v2/metrics/cluster", "等待磁盘处理的IO数量"),
    ("MinIO进程运行时长", "MinIO节点/进程", "minio_node_process_uptime_seconds", "Gauge", "可用性", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "MinIO进程运行秒数"),
    ("MinIO进程RSS内存", "MinIO节点/进程", "minio_node_process_resident_memory_bytes", "Gauge", "性能", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "MinIO进程常驻内存，字节"),
    ("MinIO进程CPU累计时间", "MinIO节点/进程", "minio_node_process_cpu_total_seconds", "Counter", "性能", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "MinIO进程CPU累计秒数；使用rate计算"),
    ("文件描述符使用率", "MinIO节点/进程", "minio_node_file_descriptor_open_total / minio_node_file_descriptor_limit_total", "派生指标", "性能", "P1", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "分子、分母均为官方目录指标；按节点计算"),
    ("IAM距上次同步时间", "MinIO IAM", "minio_node_iam_since_last_sync_millis", "Gauge", "可用性", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "距最近一次成功IAM同步的毫秒数"),
    ("IAM同步失败数", "MinIO IAM", "minio_node_iam_sync_failures", "Counter", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "IAM同步失败累计次数"),
    ("KMS在线状态", "MinIO KMS", "minio_cluster_kms_online", "Gauge", "可用性", "P0", "是", "30秒", "集群端点 /minio/v2/metrics/cluster", "1在线、0离线；仅配置KMS时适用"),
    ("KMS内部失败数", "MinIO KMS", "minio_cluster_kms_request_failure", "Counter", "异常", "P1", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "KMS内部5xx失败累计数"),
    ("ILM过期待处理任务数", "MinIO ILM", "minio_node_ilm_expiry_pending_tasks", "Gauge", "性能", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "生命周期过期待处理任务队列"),
    ("ILM转换待处理任务数", "MinIO ILM", "minio_node_ilm_transition_pending_tasks", "Gauge", "性能", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "生命周期转换待处理任务队列"),
    ("ILM遗漏即时转换任务数", "MinIO ILM", "minio_node_ilm_transition_missed_immediate_tasks", "Gauge", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "遗漏的即时ILM转换任务数"),
    ("通知目标失败事件数", "MinIO通知", "minio_notify_target_failed_events", "Gauge/计数", "异常", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "新指标；具体值/重置语义按版本核验"),
    ("通知目标队列长度", "MinIO通知", "minio_notify_target_queue_length", "Gauge", "性能", "P2", "否", "60秒", "集群端点 /minio/v2/metrics/cluster", "目标队列中暂存事件数"),
]
metrics = [list(row) + [SOURCE] for row in metric_specs]

alert_headers = [
    "关联指标名称", "告警名称", "告警责任人", "是否通知相关负责人", "是否允许修改",
    "告警阈值/触发条件", "持续时间", "告警内容", "告警级别", "是否有应急预案", "处置建议",
]
alerts = [
    ["集群健康状态", "MinIO集群健康异常", "MinIO值班负责人", "是", "否（审批后修改）", "minio_cluster_health_status状态不为健康值（按版本确认状态值）", "1分钟", "MinIO集群健康状态异常，集群={{ $labels.server }}，状态={{ $value }}", "P0", "是", "检查节点、磁盘、仲裁和MinIO日志；确认读写影响并启动故障预案"],
    ["离线节点数", "MinIO节点离线", "MinIO值班负责人", "是", "否（审批后修改）", "minio_cluster_nodes_offline_total > 0", "1分钟", "MinIO集群存在离线节点，集群={{ $labels.server }}，离线数={{ $value }}", "P0", "是", "检查节点网络、主机和MinIO进程；评估仲裁与数据冗余"],
    ["离线磁盘数", "MinIO磁盘离线", "存储技术负责人", "是", "否（审批后修改）", "minio_cluster_drive_offline_total > 0", "2分钟", "MinIO存在离线磁盘，集群={{ $labels.server }}，离线数={{ $value }}", "P1；影响仲裁/读写升级P0", "是", "检查磁盘、挂载、节点日志及硬件状态；按修复流程处理"],
    ["擦除集在线磁盘数/写仲裁值", "擦除集写入仲裁风险", "存储技术负责人", "是", "否（审批后修改）", "任一擦除集在线磁盘数低于其写仲裁值；需按标签匹配同一擦除集", "1分钟", "MinIO擦除集在线磁盘不足以满足写仲裁，集群={{ $labels.server }}", "P0", "是", "立即检查对应擦除集故障节点和磁盘，评估写入不可用及数据保护风险"],
    ["集群可用剩余容量", "MinIO可用容量不足", "存储技术负责人", "是", "否（审批后修改）", "可用容量使用率=(usable_total_bytes-usable_free_bytes)/usable_total_bytes；>80%预警、>90%严重", "5分钟", "MinIO可用容量水位过高，当前剩余={{ $value }}字节", ">80%：P1；>90%：P0", "是", "根据增长率评估耗尽时间；经审批清理或扩容，核验写入水位"],
    ["S3 5xx错误总数", "MinIO S3 5xx错误突增", "MinIO值班负责人", "是", "否（审批后修改）", "sum(rate(minio_s3_requests_5xx_errors_total[5m]))超过业务基线且请求量达到样本门槛", "5分钟", "MinIO S3 5xx错误速率异常，API={{ $labels.api }}，当前={{ $value }}", "P1；大面积业务失败升级P0", "是", "按API/节点分析服务端错误、磁盘、网络与客户端重试，确认影响业务"],
    ["S3 4xx错误总数", "MinIO S3 4xx错误突增", "MinIO应用支持负责人", "是", "否（审批后修改）", "sum(rate(minio_s3_requests_4xx_errors_total[5m]))超过业务基线", "10分钟", "MinIO S3 4xx错误速率异常，API={{ $labels.api }}，当前={{ $value }}", "P2；影响核心业务升级P1", "是", "排查权限、签名、时间偏差、请求Header和客户端参数"],
    ["S3处理中/等待请求数", "MinIO请求积压", "MinIO值班负责人", "是", "否（审批后修改）", "请求等待数持续高于压测基线并伴随TTFB上升", "5分钟", "MinIO请求积压，等待={{ $value }}，集群={{ $labels.server }}", "P1；引发超时升级P0", "是", "检查流量突增、慢请求、磁盘IO、网络和客户端重试；必要时限流/扩容"],
    ["S3首字节时间分布", "MinIO S3请求延迟升高", "MinIO值班负责人", "是", "否（审批后修改）", "按实际Distribution暴露格式计算的延迟分位数超过业务SLO；不得假设为_histogram_bucket", "5分钟", "MinIO S3请求首字节时间超过SLO，API={{ $labels.api }}", "P1；严重影响业务升级P0", "是", "先确认暴露格式和可计算分位数，再结合请求类型、节点磁盘和网络定位"],
    ["Bucket使用量/配额", "Bucket配额使用率高", "MinIO应用支持负责人", "是", "否（审批后修改）", "usage_total_bytes / quota_total_bytes > 80%；仅对已配置且配额大于0的Bucket计算", "5分钟", "Bucket容量配额使用率过高，Bucket={{ $labels.bucket }}，当前={{ $value }}%", ">80%：P2；>95%：P1", "是", "核对Bucket增长、生命周期及配额设置；与业务确认治理或调整配额"],
    ["Bucket 5xx错误数", "单Bucket 5xx错误异常", "MinIO应用支持负责人", "是", "否（审批后修改）", "按Bucket统计的5xx错误速率超过该业务基线且请求量达到样本门槛", "5分钟", "Bucket请求5xx错误异常，Bucket={{ $labels.bucket }}，当前={{ $value }}", "P1", "是", "定位Bucket/API及客户端，检查权限、对象访问、MinIO节点和服务日志"],
    ["Bucket复制近一分钟失败对象数", "Bucket复制失败", "存储技术负责人", "是", "否（审批后修改）", "minio_bucket_replication_last_minute_failed_count > 0，持续发生时告警", "5分钟", "Bucket复制持续失败，Bucket={{ $labels.bucket }}，失败={{ $value }}", "P1；关键数据/RPO风险升级P0", "是", "检查目标端健康、网络、目标容量、复制凭证及规则；评估数据一致性"],
    ["Bucket复制延迟", "Bucket复制延迟高", "存储技术负责人", "是", "否（审批后修改）", "minio_bucket_replication_latency_ms超过复制SLO", "10分钟", "Bucket复制延迟超过SLO，Bucket={{ $labels.bucket }}，延迟={{ $value }}ms", "P1", "是", "检查复制目标、网络带宽、积压量和worker状态；评估RPO"],
    ["复制链路在线状态", "站点复制链路离线", "存储技术负责人", "是", "否（审批后修改）", "minio_node_replication_link_online == 0（适用站点复制场景）", "2分钟", "MinIO复制链路离线，节点={{ $labels.server }}", "P1；RPO风险升级P0", "是", "检查两端服务、网络、DNS、证书与复制配置"],
    ["Healing失败对象数", "MinIO Healing出现失败", "存储技术负责人", "是", "否（审批后修改）", "minio_heal_objects_errors_total > 0且持续增加/多轮未恢复", "5分钟", "MinIO自愈过程中出现失败对象，当前值={{ $value }}", "P1", "是", "检查故障磁盘、对象状态、节点日志和自愈进度；保留现场信息"],
    ["磁盘超时错误数/IO错误数", "MinIO磁盘IO错误增长", "存储技术负责人", "是", "否（审批后修改）", "rate(minio_node_drive_errors_timeout[5m])或rate(minio_node_drive_errors_ioerror[5m])持续大于0", "5分钟", "MinIO数据盘IO错误持续增长，节点={{ $labels.server }}，设备={{ $labels.drive }}", "P1；影响仲裁升级P0", "是", "检查硬件SMART/控制器/链路和MinIO日志，评估数据冗余并按预案更换"],
    ["磁盘延迟", "MinIO磁盘延迟高", "存储技术负责人", "是", "否（审批后修改）", "minio_node_drive_latency_us持续超过设备和业务基线", "5分钟", "MinIO磁盘平均延迟偏高，节点={{ $labels.server }}，设备={{ $labels.drive }}，值={{ $value }}微秒", "P1；业务超时升级P0", "是", "对照设备基线检查IO等待、磁盘健康、队列及业务负载"],
    ["MinIO进程运行时长/抓取状态", "MinIO节点服务疑似重启或不可达", "MinIO值班负责人", "是", "否（审批后修改）", "Prometheus up==0，或process_uptime_seconds重置；up来自Prometheus而非MinIO指标目录", "2分钟", "MinIO节点不可达或进程运行时间重置，目标={{ $labels.instance }}", "P1；多节点故障升级P0", "是", "检查服务状态、主机事件、发布变更与进程日志"],
    ["文件描述符使用率", "MinIO文件描述符接近上限", "基础设施值班负责人", "是", "否（审批后修改）", "minio_node_file_descriptor_open_total / minio_node_file_descriptor_limit_total > 0.85", "5分钟", "MinIO进程文件描述符使用率偏高，节点={{ $labels.server }}，值={{ $value }}", "P2；接近耗尽升级P1", "是", "检查连接泄漏、并发连接、系统限制与客户端行为"],
    ["KMS在线状态", "MinIO KMS不可用", "安全/存储值班负责人", "是", "否（审批后修改）", "minio_cluster_kms_online == 0（仅启用KMS时）", "1分钟", "MinIO配置的KMS状态离线，集群={{ $labels.server }}", "P0", "是", "检查KMS服务、网络、证书和密钥访问；评估加密对象读写影响"],
    ["IAM距上次同步时间/同步失败数", "MinIO IAM同步异常", "安全平台负责人", "是", "否（审批后修改）", "距上次成功同步时间超过身份系统SLO，或同步失败率持续增长", "10分钟", "MinIO IAM数据同步异常，节点={{ $labels.server }}", "P2；影响鉴权时升级P1", "是", "检查身份源连通性、配置及日志，验证用户/策略同步状态"],
    ["ILM待处理任务数", "MinIO ILM任务积压", "存储技术负责人", "是", "否（审批后修改）", "expiry/transition pending tasks持续增长并超过业务基线", "15分钟", "MinIO生命周期任务积压，节点={{ $labels.server }}，队列={{ $value }}", "P2；影响数据保留/归档策略升级P1", "是", "核对生命周期规则、后端Tier状态、资源负载和任务处理进度"],
    ["通知目标队列长度", "MinIO事件通知队列积压", "应用平台负责人", "是", "否（审批后修改）", "minio_notify_target_queue_length持续增长且超过目标SLO", "10分钟", "MinIO通知目标队列积压，目标={{ $labels.target_id }}，队列={{ $value }}", "P2；关键事件漏送风险升级P1", "是", "检查通知目标连通性、鉴权、队列目录及下游消费状态"],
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
        ws.row_dimensions[row[0].row].height = 50
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
    table = Table(displayName=table_name, ref=ws.dimensions)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)
    for col_idx in range(1, ws.max_column + 1):
        values = [str(ws.cell(r, col_idx).value or "") for r in range(1, ws.max_row + 1)]
        width = min(max(max(len(value) for value in values) + 2, 14), 48)
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"

wb.save(OUTPUT)
print(f"已生成: {OUTPUT}")
print(f"指标 {len(metrics)} 项；告警 {len(alerts)} 项")
