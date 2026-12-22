"""Create the first local account before the Windows executable starts Flask."""
import logging
import sqlite3

from access import (PASSWORD_MAX_LENGTH, PASSWORD_MIN_LENGTH, SETUP_FILE, create_first_administrator,
                    ensure_access, has_local_users)


def complete_first_launch(database, data_directory):
    with database() as connection:
        ensure_access(connection)
        if has_local_users(connection):
            return True

    def save_account(username, password, repeated):
        with database() as connection:
            created = create_first_administrator(connection, username, password, repeated)
        if not created:
            raise ValueError('La cuenta inicial ya fue configurada. Cierra y vuelve a abrir Crowe.')
        try:
            (data_directory / SETUP_FILE).unlink(missing_ok=True)
        except OSError:
            logging.warning('No se pudo retirar el código de configuración anterior.')

    return show_wizard(save_account)


def show_wizard(save_account):
    import tkinter as tk
    from tkinter import ttk

    window = tk.Tk()
    window.title('Primer inicio · Circularizaciones Crowe')
    window.resizable(False, False)
    panel = ttk.Frame(window, padding=24)
    panel.grid(sticky='nsew')
    panel.columnconfigure(0, weight=1)

    ttk.Label(panel, text='Crea tu cuenta de administrador', font=('Segoe UI', 15, 'bold')).grid(sticky='w')
    ttk.Label(panel, text='Usarás esta cuenta para iniciar sesión y administrar los usuarios de este equipo.',
              wraplength=370).grid(sticky='w', pady=(7, 17))

    username = tk.StringVar(window)
    password = tk.StringVar(window)
    repeated = tk.StringVar(window)
    fields = []
    for label, value, masked in (('Usuario', username, False), ('Contraseña', password, True),
                                 ('Repite la contraseña', repeated, True)):
        ttk.Label(panel, text=label).grid(sticky='w')
        entry = ttk.Entry(panel, textvariable=value, show='•' if masked else '', width=44)
        entry.grid(sticky='ew', pady=(4, 11))
        fields.append(entry)

    ttk.Label(panel, text=f'Usa entre {PASSWORD_MIN_LENGTH} y {PASSWORD_MAX_LENGTH} caracteres para la contraseña.').grid(sticky='w')
    message = tk.StringVar(window)
    ttk.Label(panel, textvariable=message, foreground='#9e2424', wraplength=370).grid(sticky='w', pady=(6, 10))
    buttons = ttk.Frame(panel)
    buttons.grid(sticky='e')

    completed = False

    def submit():
        nonlocal completed
        try:
            save_account(username.get(), password.get(), repeated.get())
        except ValueError as exc:
            message.set(str(exc))
            return
        except sqlite3.Error:
            message.set('No se pudo guardar la cuenta. Vuelve a intentarlo.')
            return
        completed = True
        window.destroy()

    ttk.Button(buttons, text='Cancelar', command=window.destroy).pack(side='left', padx=(0, 8))
    ttk.Button(buttons, text='Crear cuenta y abrir', command=submit).pack(side='left')
    window.bind('<Return>', lambda _: submit())
    fields[0].focus_set()
    window.mainloop()
    return completed
