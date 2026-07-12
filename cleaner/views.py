import os
from django.conf import settings
from django.shortcuts import render
from django.http import HttpResponse, JsonResponse
from django.views.decorators.http import require_POST
from django.views.decorators.csrf import csrf_exempt

from .utils.xlsx_processor import (
    analyze_file,
    process_file,
    is_encrypted_file,
    unlock_vba_project,
    inspect_dependencies,
    analyze_macros,
    generate_fix_report,
)


# Расширения, которые принимает каждая ручка
CLEAN_EXTS    = ('.xlsx', '.xlsm')
INSPECT_EXTS  = ('.xlsx', '.xlsm', '.xlsb')
VBA_EXTS      = ('.xlsm', '.xlsb', '.xltm', '.xlam', '.xls', '.xla')


def _check_ext(f, allowed):
    name = (f.name or '').lower()
    if not name.endswith(allowed):
        return JsonResponse(
            {'error': f'Поддерживаются только файлы: {", ".join(allowed)}'},
            status=400,
        )
    return None


def _check_size(f):
    """Жёсткая проверка размера — на случай если фронт пропустил."""
    max_size = getattr(settings, 'MAX_UPLOAD_SIZE', 200 * 1024 * 1024)
    size = getattr(f, 'size', None)
    if size is not None and size > max_size:
        return JsonResponse({
            'error': (
                f'Файл слишком большой ({size / 1024 / 1024:.1f} МБ). '
                f'Максимум — {max_size // 1024 // 1024} МБ.'
            )
        }, status=413)
    return None


def _read_upload(f):
    """
    Читает загруженный файл целиком в bytes, экономно по памяти.

    Если Django сложил крупный файл во временный файл на диске
    (TemporaryUploadedFile), читаем его блоками и склеиваем — так мы
    не дублируем 160-мегабайтный файл в ОЗУ внутри обработчика.
    Для мелких файлов (InMemoryUploadedFile) это просто .read().
    """
    chunks = []
    for chunk in f.chunks(chunk_size=4 * 1024 * 1024):  # по 4 МБ
        chunks.append(chunk)
    return b''.join(chunks)


def index(request):
    return render(request, 'cleaner/index.html')


@csrf_exempt
@require_POST
def analyze(request):
    """Анализирует файл и возвращает JSON с информацией о нём."""
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, CLEAN_EXTS) or _check_size(f)
    if err:
        return err

    try:
        file_bytes = _read_upload(f)
        result = analyze_file(file_bytes)
        return JsonResponse(result)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка при анализе файла: {str(e)}'}, status=500)


@csrf_exempt
@require_POST
def clean(request):
    """Обрабатывает файл согласно выбранным опциям и возвращает очищенный файл."""
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, CLEAN_EXTS) or _check_size(f)
    if err:
        return err

    options = {
        'clear_all_formatting':          request.POST.get('clear_all_formatting') == 'true',
        'clear_fills_borders':           request.POST.get('clear_fills_borders') == 'true',
        'fix_used_range':                request.POST.get('fix_used_range') == 'true',
        'remove_sheet_protection':       request.POST.get('remove_sheet_protection') == 'true',
        'break_external_links':          request.POST.get('break_external_links') == 'true',
        'remove_comments':               request.POST.get('remove_comments') == 'true',
        'remove_conditional_formatting': request.POST.get('remove_conditional_formatting') == 'true',
        'remove_hyperlinks':             request.POST.get('remove_hyperlinks') == 'true',
        'remove_formulas_keep_values':   request.POST.get('remove_formulas_keep_values') == 'true',
        'remove_workbook_protection':    request.POST.get('remove_workbook_protection') == 'true',
        'remove_open_password':          request.POST.get('remove_open_password') == 'true',
        'optimize_dependencies':         request.POST.get('optimize_dependencies') == 'true',
        'password':                      request.POST.get('password', ''),
    }

    if not any(v for k, v in options.items() if k != 'password'):
        return JsonResponse({'error': 'Выберите хотя бы одну операцию'}, status=400)

    try:
        file_bytes = _read_upload(f)
        result_bytes = process_file(file_bytes, options)

        original_name, ext = os.path.splitext(f.name)
        ext = ext.lower() if ext else '.xlsx'
        out_name = f'{original_name}_cleaned{ext}'

        ctype = (
            'application/vnd.ms-excel.sheet.macroEnabled.12'
            if ext == '.xlsm'
            else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

        response = HttpResponse(result_bytes, content_type=ctype)
        response['Content-Disposition'] = f'attachment; filename="{out_name}"'
        return response

    except ValueError as e:
        return JsonResponse({'error': str(e)}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка при обработке файла: {str(e)}'}, status=500)


@csrf_exempt
@require_POST
def unlock_vba(request):
    """Снимает защиту с VBA-проекта (макросов)."""
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, VBA_EXTS) or _check_size(f)
    if err:
        return err

    try:
        file_bytes = _read_upload(f)
        result = unlock_vba_project(file_bytes, filename=f.name)
    except ValueError as e:
        return JsonResponse({'error': str(e)}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка снятия защиты VBA: {str(e)}'}, status=500)

    if not result['changed']:
        return JsonResponse({
            'changed': False,
            'patches': 0,
            'message': result['message'],
        }, status=200)

    original_name, ext = os.path.splitext(f.name)
    out_name = f'{original_name}_vba_unlocked{ext}'

    if ext.lower() == '.xls':
        ctype = 'application/vnd.ms-excel'
    elif ext.lower() == '.xlsb':
        ctype = 'application/vnd.ms-excel.sheet.binary.macroEnabled.12'
    else:
        ctype = 'application/vnd.ms-excel.sheet.macroEnabled.12'

    response = HttpResponse(result['data'], content_type=ctype)
    response['Content-Disposition'] = f'attachment; filename="{out_name}"'
    response['X-VBA-Patches'] = str(result['patches'])
    response['X-VBA-Message'] = result['message'][:300]
    response['Access-Control-Expose-Headers'] = (
        'X-VBA-Patches, X-VBA-Message, Content-Disposition'
    )
    return response


@csrf_exempt
@require_POST
def inspect_links(request):
    """
    Аудит зависимостей и причин медленного открытия файла.
    Возвращает структурированный JSON-отчёт.
    """
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, INSPECT_EXTS) or _check_size(f)
    if err:
        return err

    try:
        file_bytes = _read_upload(f)
        if is_encrypted_file(file_bytes):
            return JsonResponse({
                'error': 'Файл зашифрован паролем на открытие. '
                         'Снимите пароль и повторите анализ.'
            }, status=400)
        report = inspect_dependencies(file_bytes, filename=f.name)
        return JsonResponse(report)
    except ValueError as e:
        return JsonResponse({'error': str(e)}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка анализа зависимостей: {str(e)}'}, status=500)


@csrf_exempt
@require_POST
def analyze_macros_view(request):
    """
    Полный анализ макросов VBA: список модулей, размеры, антипаттерны
    и рекомендации по оптимизации. Поддерживает .xlsm/.xlsb/.xltm/.xlam/.xls.
    """
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, VBA_EXTS) or _check_size(f)
    if err:
        return err

    try:
        file_bytes = _read_upload(f)
        if is_encrypted_file(file_bytes) and not f.name.lower().endswith('.xls'):
            return JsonResponse({
                'error': 'Файл зашифрован паролем на открытие. '
                         'Снимите пароль и повторите анализ макросов.'
            }, status=400)
        report = analyze_macros(file_bytes, filename=f.name)
        return JsonResponse(report)
    except ValueError as e:
        return JsonResponse({'error': str(e)}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка анализа макросов: {str(e)}'}, status=500)


@csrf_exempt
@require_POST
def macros_fix_report_view(request):
    """
    Текстовый отчёт по правкам макросов: построчно, что и где изменить.
    Сам файл НЕ меняется — это всегда безопаснее, чем переписывать VBA.
    """
    f = request.FILES.get('file')
    if not f:
        return JsonResponse({'error': 'Файл не передан'}, status=400)

    err = _check_ext(f, VBA_EXTS) or _check_size(f)
    if err:
        return err

    try:
        file_bytes = _read_upload(f)
        if is_encrypted_file(file_bytes) and not f.name.lower().endswith('.xls'):
            return JsonResponse({
                'error': 'Файл зашифрован паролем на открытие. '
                         'Снимите пароль и сформируйте отчёт заново.'
            }, status=400)
        text = generate_fix_report(file_bytes, filename=f.name)
        # Имя файла отчёта — рядом с исходным
        base = f.name.rsplit('.', 1)[0] or 'macros'
        out_name = f'{base}__vba_fix_report.txt'
        resp = HttpResponse(text.encode('utf-8'), content_type='text/plain; charset=utf-8')
        resp['Content-Disposition'] = f'attachment; filename="{out_name}"'
        return resp
    except ValueError as e:
        return JsonResponse({'error': str(e)}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Ошибка формирования отчёта: {str(e)}'}, status=500)
