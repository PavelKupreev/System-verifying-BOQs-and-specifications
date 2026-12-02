"""Run expensive parsing in a disposable process with a real deadline."""
import multiprocessing


def _execute(pipe, function, args, kwargs):
    try:
        pipe.send((True, function(*args, **kwargs)))
    except Exception as error:
        pipe.send((False, str(error) or 'Неподдерживаемая структура файла. Выберите другую область или страницу.'))
    finally:
        pipe.close()


def bounded(function, *args, timeout=45, **kwargs):
    context = multiprocessing.get_context('spawn')
    receiver, sender = context.Pipe(duplex=False)
    process = context.Process(target=_execute, args=(sender, function, args, kwargs), daemon=True)
    process.start()
    sender.close()
    try:
        if not receiver.poll(timeout):
            raise TimeoutError(f'Обработка превысила {timeout} с и остановлена. Возможно, структура файла пока не поддерживается. Выделите меньшую область или проверьте другую страницу. Excel и сохранённые правки не потеряны.')
        try:
            ok, result = receiver.recv()
        except EOFError:
            raise ValueError('Обработчик файла завершился с ошибкой. Excel и правки сохранены.') from None
        if not ok:
            raise ValueError(result)
        return result
    finally:
        receiver.close()
        process.join(.2)
        if process.is_alive():
            process.terminate()
            process.join(2)
        process.close()
