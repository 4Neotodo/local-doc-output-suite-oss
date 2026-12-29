"""Bounded whole-source scheduling on existing application services."""
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
from threading import BoundedSemaphore
from time import monotonic

from local_doc_output.ai_structuring import AIInvocationError, StructuredResultError, safe_failure_diagnostic
from .recognition import extract_source, recognition_policy


def recognize_sources(descriptor, service, sources, *, max_concurrency=1, visual_service=None, purposes=(),
                      selected_purchases=False, misplaced=False):
    ordered = list(sources)
    policy = recognition_policy()
    capacity = min(max(1, int(max_concurrency)), policy['max_concurrency'])
    concurrency = min(capacity, len(ordered) or 1)
    split = capacity > 1 and 'customs_workbooks' in purposes and bool({'review_report', 'final_workbooks'}.intersection(purposes))
    request_gate = BoundedSemaphore(capacity) if split else None
    started = monotonic()

    def work(index, source):
        if service is None:
            return index, (source, None, '应用未提供模型服务')
        try:
            options = {'purposes': purposes} if purposes else {}
            if split:
                options.update(request_gate=request_gate, allow_split=True)
            if selected_purchases:
                options['selected_purchase'] = True
            if misplaced:
                options['misplaced'] = True
            result = extract_source(descriptor, service, source, visual_service=visual_service, policy=policy, **options)
            return index, (source, result, None)
        except Exception as error:
            source.recognition_stats = {'failure_code': safe_failure_diagnostic(error).code}
            return index, (source, None, ('识别服务没有交回这份文件的可用内容（已自动重问过），不是文件的问题，请稍后重新处理；其他资料继续处理。'
                                          if isinstance(error, (AIInvocationError, StructuredResultError)) else
                                          '本文件未完成识别，请核对原件是否可正常读取；其他资料继续处理。'))

    if concurrency == 1:
        completed = [work(index, source) for index, source in enumerate(ordered)]
    else:
        with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix='bl-source') as executor:
            # Start larger intact sources first to reduce the queue's long tail.
            # This is a size ordering, not a tokenizer or a row-splitting rule.
            scheduled = sorted(enumerate(ordered), key=lambda pair: len(pair[1].material.content.encode('utf-8')), reverse=True)
            pending = [executor.submit(copy_context().run, work, index, source) for index, source in scheduled]
            completed = [future.result() for future in as_completed(pending)]
    # Completion order must not change source IDs, report order or diagnostics.
    results = [result for _, result in sorted(completed, key=lambda item: item[0])]
    return results, dict(policy=policy['policy'], effective_concurrency=concurrency,
        elapsed_ms=round((monotonic() - started) * 1000), whole_source_requests=True,
        group_count=len(ordered), grouping='one_whole_source_per_group',
        sources=[dict(source_id=source.source_id, **getattr(source, 'recognition_stats', {})) for source in ordered])
