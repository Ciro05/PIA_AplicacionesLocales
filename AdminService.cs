using System.IO;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using Microsoft.UI;
using System.Text.Json;
using System.Diagnostics;
using Microsoft.UI.Xaml;

namespace Formulario_1
{
    internal class AdminService
    {
        // =====================================================
        // ABRIR PANEL ADMIN
        // =====================================================

        public static async Task AbrirPanelAdmin(Page pagina)
        {
            var loginAdmin = await MostrarDialogoAdmin(pagina);

            if (loginAdmin != null)
            {
                if (EsAdminValido(loginAdmin.Value.User, loginAdmin.Value.Pass))
                {
                    await MostrarOpcionesAdmin(pagina);
                }
                else
                {
                    await MostrarMensaje(pagina,
                        "Acceso Denegado",
                        "Se requieren credenciales de Administrador.");
                }
            }
        }

        // =====================================================
        // LOGIN ADMIN
        // =====================================================

        private static async Task<(string User, string Pass)?> MostrarDialogoAdmin(Page pagina)
        {
            var userBox = new TextBox { Header = "Usuario Admin" };
            var passBox = new PasswordBox { Header = "Contraseña Admin" };

            var stack = new StackPanel
            {
                Children = { userBox, passBox },
                Spacing = 10
            };

            var dialog = new ContentDialog
            {
                Title = "Autorización Requerida",
                Content = stack,
                PrimaryButtonText = "Autorizar",
                CloseButtonText = "Cancelar",
                XamlRoot = pagina.Content.XamlRoot
            };

            var result = await dialog.ShowAsync();

            return result == ContentDialogResult.Primary
                ? (userBox.Text, passBox.Password)
                : null;
        }

        // =====================================================
        // MENÚ ADMIN
        // =====================================================

        private static async Task MostrarOpcionesAdmin(Page pagina)
        {
            var dialog = new ContentDialog
            {
                Title = "Administración de Usuarios",
                Content = "Selecciona una opción",
                PrimaryButtonText = "Agregar Usuario",
                SecondaryButtonText = "Eliminar Usuario",
                CloseButtonText = "Salir",
                XamlRoot = pagina.Content.XamlRoot
            };

            var result = await dialog.ShowAsync();

            if (result == ContentDialogResult.Primary)
            {
                await MostrarDialogoNuevoUsuario(pagina);
            }
            else if (result == ContentDialogResult.Secondary)
            {
                await MostrarDialogoEliminarUsuario(pagina);
            }
        }

        // =====================================================
        // REGISTRAR USUARIO
        // =====================================================

        private static async Task MostrarDialogoNuevoUsuario(Page pagina)
        {
            var newUser = new TextBox { Header = "Nuevo Usuario" };
            var newPass = new PasswordBox { Header = "Contraseña" };

            var newRol = new ComboBox { Header = "Rol" };
            newRol.Items.Add("Admin");
            newRol.Items.Add("Doctor");
            newRol.Items.Add("Recepcion");
            newRol.SelectedIndex = 1;

            // Mensajero de errores interno — se muestra en rojo dentro del diálogo
            var txtError = new TextBlock
            {
                Foreground = new SolidColorBrush(Colors.Red),
                Text = "",
                TextWrapping = TextWrapping.Wrap,
                FontSize = 12,
                Visibility = Visibility.Collapsed
            };

            var stack = new StackPanel
            {
                Children = { newUser, newPass, newRol, txtError },
                Spacing = 10
            };

            var dialog = new ContentDialog
            {
                Title = "Registrar Usuario",
                Content = stack,
                PrimaryButtonText = "Guardar",
                CloseButtonText = "Cancelar",
                XamlRoot = pagina.Content.XamlRoot
            };

            dialog.PrimaryButtonClick += async (s, e) =>
            {
                // Siempre cancelamos el cierre automático para validar primero
                e.Cancel = true;

                // Limpiar error previo
                txtError.Text = "";
                txtError.Visibility = Visibility.Collapsed;

                string user = newUser.Text;
                string pass = newPass.Password;

                // Validar usuario
                if (string.IsNullOrWhiteSpace(user))
                {
                    txtError.Text = "El usuario es obligatorio.";
                    txtError.Visibility = Visibility.Visible;
                    return;
                }

                // Validar contraseña con todos los requisitos
                string errorPass = ValidarPassword(pass);

                if (errorPass != null)
                {
                    // Mostrar el error en rojo dentro del mismo diálogo, sin cerrarlo
                    txtError.Text = errorPass;
                    txtError.Visibility = Visibility.Visible;
                    return;
                }

                // Verificar si el usuario ya existe
                try
                {
                    GuardarNuevoUsuario(user, pass, (string)newRol.SelectedItem);
                }
                catch (Exception ex)
                {
                    txtError.Text = ex.Message;
                    txtError.Visibility = Visibility.Visible;
                    return;
                }

                // Todo correcto — cerrar diálogo y mostrar éxito
                dialog.Hide();
                await Task.Delay(200);
                await MostrarMensaje(pagina, "Éxito", "Usuario creado correctamente.");
            };

            await dialog.ShowAsync();
        }


        // =====================================================
        // ELIMINAR USUARIO
        // =====================================================

        private static async Task MostrarDialogoEliminarUsuario(Page pagina)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            if (!File.Exists(ruta))
            {
                await MostrarMensaje(pagina, "Error", "No hay usuarios.");
                return;
            }

            var lista = JsonSerializer.Deserialize<List<UsuarioAcceso>>(
                File.ReadAllText(ruta))
                ?? new List<UsuarioAcceso>();

            var combo = new ComboBox
            {
                Header = "Selecciona el usuario",
                HorizontalAlignment = Microsoft.UI.Xaml.HorizontalAlignment.Stretch
            };

            foreach (var u in lista)
            {
                combo.Items.Add(u.Usuario);
            }

            var dialog = new ContentDialog
            {
                Title = "Eliminar Usuario",
                Content = combo,
                PrimaryButtonText = "Eliminar",
                CloseButtonText = "Cancelar",
                XamlRoot = pagina.Content.XamlRoot
            };

            // 1. Capturar el resultado del diálogo principal
            var result = await dialog.ShowAsync();

            // 2. Si el usuario presionó "Eliminar" y seleccionó a alguien
            if (result == ContentDialogResult.Primary && combo.SelectedItem is string nombreUsuario)
            {
                var usuarioAEliminar = lista.FirstOrDefault(x => x.Usuario == nombreUsuario);

                if (usuarioAEliminar != null)
                {
                    // 3. Si es Doctor, ejecutar la reasignación (el diálogo anterior ya se cerró)
                    if (usuarioAEliminar.Rol == "Doctor")
                    {
                        if (pagina is FormularioPage formulario)
                        {
                            bool reasignado = await formulario.ReasignarCitasDoctor(nombreUsuario);

                            // Si el usuario canceló la reasignación, no borrar
                            if (!reasignado) return;
                        }
                    }

                    // 4. Eliminar de la lista y guardar el JSON
                    lista.Remove(usuarioAEliminar);

                    File.WriteAllText(ruta,
                        JsonSerializer.Serialize(lista,
                        new JsonSerializerOptions { WriteIndented = true }));

                    // 5. Refrescar la UI principal
                    if (pagina is FormularioPage f)
                    {
                        f.CargarDoctores();
                        await MostrarMensaje(pagina, "Éxito", $"El usuario {nombreUsuario} ha sido eliminado.");
                    }
                }
            }
        }

        // =====================================================
        // VALIDAR CONTRASEÑA
        // =====================================================

        private static string ValidarPassword(string password)
        {
            if (password.Length < 8)
                return "La contraseña debe tener al menos 8 caracteres.";

            if (!password.Any(char.IsUpper))
                return "Debe contener al menos una mayúscula.";

            if (!password.Any(char.IsLower))
                return "Debe contener al menos una minúscula.";

            if (!password.Any(char.IsDigit))
                return "Debe contener al menos un número.";

            return null; // válida
        }

        // =====================================================
        // VALIDAR ADMIN
        // =====================================================

        private static bool EsAdminValido(string user, string pass)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            if (!File.Exists(ruta)) return false;

            var usuarios = JsonSerializer.Deserialize<List<UsuarioAcceso>>(
                File.ReadAllText(ruta));

            return usuarios != null &&
                   usuarios.Any(u =>
                       u.Usuario == user &&
                       u.Password == pass &&
                       u.Rol == "Admin");
        }

        // =====================================================
        // GUARDAR USUARIO
        // =====================================================

        private static void GuardarNuevoUsuario(string user, string pass, string rol)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            var lista = JsonSerializer.Deserialize<List<UsuarioAcceso>>(
                File.ReadAllText(ruta))
                ?? new List<UsuarioAcceso>();

            if (lista.Any(u => u.Usuario.Equals(user, StringComparison.OrdinalIgnoreCase)))
                throw new Exception("El usuario ya existe.");

            lista.Add(new UsuarioAcceso
            {
                Usuario = user,
                Password = pass,
                Rol = rol
            });

            File.WriteAllText(ruta,
                JsonSerializer.Serialize(lista,
                new JsonSerializerOptions
                {
                    WriteIndented = true
                }));
        }

        // =====================================================
        // MENSAJES
        // =====================================================

        private static async Task MostrarMensaje(
            Page pagina,
            string titulo,
            string mensaje)
        {
            var dialog = new ContentDialog
            {
                Title = titulo,
                Content = mensaje,
                CloseButtonText = "OK",
                XamlRoot = pagina.Content.XamlRoot
            };

            await dialog.ShowAsync();
        }
    }
}
