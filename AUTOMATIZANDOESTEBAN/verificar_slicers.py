import os
import sys
import xlwings as xw


def verificar(path):
    app = xw.App(visible=False, add_book=False)
    wb = None
    try:
        wb = app.books.open(path)
        print('Sheets:', [s.name for s in wb.sheets])
        try:
            seg = wb.sheets['Segmentación']
            print("Segmentación: OK")
        except Exception as e:
            seg = None
            print('Segmentación no existe:', e)
        # Intentar leer SlicerCaches a nivel de workbook
        caches = None
        try:
            caches = wb.api.SlicerCaches
        except Exception as e:
            print('wb.api.SlicerCaches no disponible:', e)
        if caches is None:
            try:
                caches = wb.app.api.ActiveWorkbook.SlicerCaches
            except Exception as e:
                print('ActiveWorkbook.SlicerCaches no disponible:', e)
        if caches is not None:
            try:
                count = caches.Count
            except Exception as e:
                print('No se pudo leer SlicerCaches.Count:', e)
                count = None
            print('SlicerCaches.Count =', count)
            try:
                names = [c.SourceName for c in caches]
            except Exception:
                names = []
            print('SlicerCaches SourceNames:', names)
        else:
            print('SlicerCaches no disponible')
        if seg is not None:
            shapes = seg.api.Shapes
            print('Shapes on Segmentación:', shapes.Count)
            slicers = []
            for i in range(1, shapes.Count + 1):
                sh = shapes.Item(i)
                name = sh.Name
                if 'Slicer' in name:
                    slicers.append(name)
            print('Slicers on Segmentación:', slicers)
    finally:
        try:
            if wb is not None:
                wb.close(save_changes=False)
        except Exception:
            pass
        app.quit()


if __name__ == '__main__':
    ruta = sys.argv[1] if len(sys.argv) > 1 else os.path.abspath('INFORME_OFE_TEMPLATE_TEST_OFESEG.xlsx')
    print('Archivo:', ruta)
    verificar(ruta)
