import win32com.client

NO_INFO_MSG = "Няма информация"

def get_driver_data_wmi():
    """
    Извлича информация за драйверите чрез WMI.
    Осигурява по-надежден достъп до системната информация.
    """
    drivers = []
    
    try:
        wmi = win32com.client.GetObject("winmgmts:")
        
        # 1. Извличане на PnP драйвери (за mapping на подписи и версии)
        pnp_map = {}
        try:
            pnp_drivers = wmi.ExecQuery("SELECT DeviceName, Manufacturer, Signer, IsSigned, HardWareID, DriverVersion FROM Win32_PnPSignedDriver")
            for d in pnp_drivers:
                if d.DeviceName:
                    pnp_map[d.DeviceName] = {
                        "IsSigned": d.IsSigned,
                        "Signer": d.Signer if d.Signer else NO_INFO_MSG,
                        "Manufacturer": d.Manufacturer if d.Manufacturer else NO_INFO_MSG,
                        "Version": d.DriverVersion if d.DriverVersion else NO_INFO_MSG
                    }
        except Exception as e:
            print(f"Грешка при WMI PnP заявка: {e}")

        # 2. Извличане на всички системни драйвери
        system_drivers = wmi.ExecQuery("SELECT Name, DisplayName, State, PathName, ServiceType FROM Win32_SystemDriver")
        
        for d in system_drivers:
            name = d.Name
            display_name = d.DisplayName
            state = d.State
            path = d.PathName
            service_type = d.ServiceType
            
            # Нормализиране на типа услуга
            if service_type:
                service_type = service_type.replace(" Driver", "")
                if "Kernel" in service_type:
                    service_type = service_type.replace("Kernel", "Ядро")
                if "File System" in service_type:
                    service_type = service_type.replace("File System", "Файлова Система")
                if "Adapter" in service_type:
                    service_type = service_type.replace("Adapter", "Адаптер")
                if "Recognizer" in service_type:
                    service_type = service_type.replace("Recognizer", "Разпознавател")
            
            # Превод на статус
            if state == "Running":
                state = "Работещ"
            elif state == "Stopped":
                state = "Спрял"
            
            # Търсене на информация за подпис
            sig_info = pnp_map.get(display_name)
            
            is_signed = "Неизвестен"
            signer = NO_INFO_MSG
            manufacturer = NO_INFO_MSG
            version = NO_INFO_MSG
            
            if sig_info:
                if sig_info["IsSigned"]:
                    is_signed = "Подписан"
                else:
                    is_signed = "Неподписан"
                signer = sig_info["Signer"]
                manufacturer = sig_info["Manufacturer"]
                version = sig_info["Version"]

            driver_entry = {
                "Name": name,
                "DisplayName": display_name,
                "Type": service_type,
                "State": state,
                "Path": path if path else "",
                "Signature": is_signed,
                "Signer": signer,
                "Manufacturer": manufacturer,
                "Version": version
            }
            drivers.append(driver_entry)
            
    except Exception as e:
        print(f"Грешка в get_driver_data_wmi: {e}")
        return []

    return drivers

def get_drivers():
    """Фасада за основното приложение."""
    return get_driver_data_wmi()

if __name__ == "__main__":
    import time
    start = time.time()
    d = get_drivers()
    end = time.time()
    print(f"Заредени {len(d)} драйвера за {end - start:.2f} секунди")
    if d:
        print(d[0])
