"""
Inspecciona EN DETALLE las celdas del archivo manual para entender
cómo están conectadas a las PivotTables.
"""
import xlwings as xw

def inspect_manual_formulas():
    file_path = r"C:\Users\ecpereira\OneDrive - Universidad del Norte\General - EQUIPO IM PLANEACIÓN\PRACTICANTE\2025\2025-30\AUTOMATIZANDOESTEBAN (1)\AUTOMATIZANDOESTEBAN\Informe de Calidad OFE 202530.xlsx"
    
    print(f"🔍 INSPECCIONANDO FÓRMULAS EN T+G DEL ARCHIVO MANUAL\n")
    print("=" * 80)
    
    app = xw.App(visible=False, add_book=False)
    try:
        app.api.DisplayAlerts = False
        app.api.ScreenUpdating = False
    except:
        pass
    
    try:
        wb = app.books.open(file_path)
        
        # Buscar hoja T+G
        tg_sheet = None
        for sheet in wb.sheets:
            if "T+G" in sheet.name or "T&G" in sheet.name:
                tg_sheet = sheet
                break
        
        if not tg_sheet:
            print("❌ Hoja T+G no encontrada")
            return
        
        print(f"✓ Hoja encontrada: {tg_sheet.name}\n")
        print("-" * 80)
        print("\n📋 MUESTRA DE FÓRMULAS EN T+G (primeras 20):\n")
        
        formulas_found = []
        
        # Iterar por las primeras filas y columnas
        for row_idx in range(1, 51):  # Primeras 50 filas
            for col_idx in range(1, 31):  # Primeras 30 columnas
                try:
                    cell = tg_sheet.range((row_idx, col_idx))
                    formula = cell.formula
                    
                    if formula and formula.startswith('='):
                        formulas_found.append({
                            'address': cell.address,
                            'formula': formula[:200]  # Truncar si es muy larga
                        })
                        
                        if len(formulas_found) >= 20:
                            break
                except:
                    continue
            
            if len(formulas_found) >= 20:
                break
        
        # Mostrar las fórmulas
        for item in formulas_found:
            print(f"{item['address']:8s}: {item['formula']}")
        
        # Buscar si hay GETPIVOTDATA
        print("\n" + "=" * 80)
        print("\n🔎 BUSCANDO PATRONES ESPECÍFICOS:\n")
        
        has_getpivotdata = any('GETPIVOTDATA' in f['formula'].upper() for f in formulas_found)
        has_countif = any('COUNTIF' in f['formula'].upper() for f in formulas_found)
        has_sumif = any('SUMIF' in f['formula'].upper() for f in formulas_found)
        
        print(f"  GETPIVOTDATA encontrado: {'✓ SÍ' if has_getpivotdata else '✗ NO'}")
        print(f"  COUNTIF encontrado:      {'✓ SÍ' if has_countif else '✗ NO'}")
        print(f"  SUMIF encontrado:        {'✓ SÍ' if has_sumif else '✗ NO'}")
        
        if has_getpivotdata:
            print("\n📌 EJEMPLOS DE GETPIVOTDATA:")
            for item in formulas_found:
                if 'GETPIVOTDATA' in item['formula'].upper():
                    print(f"  {item['address']}: {item['formula']}")
        
        wb.close()
        print("\n" + "=" * 80)
    
    except Exception as e:
        print(f"\n❌ ERROR: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        try:
            app.quit()
        except:
            pass

if __name__ == "__main__":
    inspect_manual_formulas()
