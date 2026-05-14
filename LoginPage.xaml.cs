using Microsoft.UI;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Text.Unicode;
using System.Threading.Tasks;

namespace Formulario_1
{
    public sealed partial class LoginPage : Page
    {
        // --- CONSTRUCTOR ---

        public LoginPage()
        {
            this.InitializeComponent();
            SuscribirEventosTexto();
        }



        // =====================================================
        //                    INICIO DE SESIÓN
        // =====================================================
        private async void Login_Click(object sender, RoutedEventArgs e)
        {
            string user = txtUsuario.Text;
            string pass = txtPassword.Password;

            // Validación básica
            if (string.IsNullOrWhiteSpace(user) || string.IsNullOrWhiteSpace(pass))
            {
                await MostrarMensaje("Atención", "Por favor, completa ambos campos.");
                return;
            }

            string resultado = ObtenerResultadoValidacion(user, pass);

            if (resultado == "OK")
            {
                GuardarDatosLogin(user, true);
                MainWindow mainWindow = (MainWindow)App.MainAppWindow;

                mainWindow.AppFrame.Navigate(typeof(FormularioPage));
            }
            else
            {
                await MostrarMensaje("Error de Acceso", resultado);
            }
        }

        private bool TieneCaracteresRepetidos(string texto)
        {
            return Regex.IsMatch(texto, @"(.)\1{5,}");
        }

        private void MostrarAlerta(TextBlock tb, string mensaje)
        {
            tb.Text = mensaje;
            tb.Visibility = Visibility.Visible;
        }

        private void OcultarAlerta(TextBlock tb)
        {
            tb.Text = "";
            tb.Visibility = Visibility.Collapsed;
        }

        private void SuscribirEventosTexto()
        {
            txtUsuario.BeforeTextChanging += (s, e) =>
            {
                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertUsuario, "No se permiten caracteres repetidos.");
                }
                else
                {
                    OcultarAlerta(alertUsuario);
                }
            };
        }


        // =====================================================
        //          PANEL ADMIN (REGISTRAR / ELIMINAR)
        // =====================================================


        // --- MENÚ DE OPCIONES ADMIN ---
        private async Task MostrarOpcionesAdmin()
        {
            var dialog = new ContentDialog
            {
                Title = "Administración de Usuarios",
                Content = "Selecciona una opción",
                PrimaryButtonText = "Agregar Usuario",
                SecondaryButtonText = "Eliminar Usuario",
                CloseButtonText = "Salir",
                XamlRoot = this.Content.XamlRoot
            };

            var result = await dialog.ShowAsync();

            if (result == ContentDialogResult.Primary)
            {
                await MostrarDialogoNuevoUsuario();
            }
            else if (result == ContentDialogResult.Secondary)
            {
                await MostrarDialogoEliminarUsuario();
            }
            else
            {
                await ConfirmarSalidaAdmin();
            }
        }

        // --- CONFIRMAR SALIDA DEL PANEL ADMIN ---
        private async Task ConfirmarSalidaAdmin()
        {
            var confirm = new ContentDialog
            {
                Title = "Confirmar salida",
                Content = "¿Seguro que deseas salir del panel de administración?",
                PrimaryButtonText = "Sí",
                CloseButtonText = "No",
                XamlRoot = this.Content.XamlRoot
            };

            if (await confirm.ShowAsync() == ContentDialogResult.Primary)
            {
                MainWindow mainWindow = (MainWindow)App.MainAppWindow;
                mainWindow.AppFrame.Navigate(typeof(FormularioPage));
            }
            else
            {
                await MostrarOpcionesAdmin();
            }
        }

        // =====================================================
        //                  ELIMINAR USUARIO
        // =====================================================
        private async Task MostrarDialogoEliminarUsuario()
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            if (!File.Exists(ruta))
            {
                await MostrarMensaje("Error", "No hay usuarios registrados.");
                return;
            }

            var lista = JsonSerializer.Deserialize<List<UsuarioAcceso>>(File.ReadAllText(ruta))
                        ?? new List<UsuarioAcceso>();

            var combo = new ComboBox { Header = "Selecciona usuario" };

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
                XamlRoot = this.Content.XamlRoot
            };

            dialog.PrimaryButtonClick += async (s, e) =>
            {
                e.Cancel = true;

                if (combo.SelectedItem is not string usuarioEliminar)
                {
                    await MostrarMensaje("Error", "Selecciona un usuario.");
                    return;
                }

                lista.RemoveAll(u => u.Usuario == usuarioEliminar);

                File.WriteAllText(ruta, JsonSerializer.Serialize(lista,
                    new JsonSerializerOptions { WriteIndented = true }));

                dialog.Hide();

                await MostrarMensaje("Éxito", "Usuario eliminado correctamente.");

                await MostrarOpcionesAdmin();
            };

            await dialog.ShowAsync();
        }

        // =====================================================
        //                 REGISTRAR USUARIO
        // =====================================================
        private async Task MostrarDialogoNuevoUsuario()
        {
            var newUser = new TextBox { Header = "Nuevo Usuario" };
            var newPass = new PasswordBox { Header = "Nueva Contraseña" };

            var newRol = new ComboBox { Header = "Rol" };
            newRol.Items.Add("Admin");
            newRol.Items.Add("Doctor");
            newRol.Items.Add("Recepcion");
            newRol.SelectedIndex = 1;

            // Mensajero de errores interno — se muestra en rojo dentro del diálogo
            var txtErrorInterno = new TextBlock
            {
                Foreground = new SolidColorBrush(Colors.Red),
                Text = "",
                TextWrapping = TextWrapping.Wrap,
                FontSize = 12,
                Visibility = Visibility.Collapsed
            };

            var stack = new StackPanel
            {
                Children = { newUser, newPass, newRol, txtErrorInterno },
                Spacing = 10
            };

            var dialog = new ContentDialog
            {
                Title = "Registrar Nuevo Usuario",
                Content = stack,
                PrimaryButtonText = "Guardar",
                CloseButtonText = "Cancelar",
                XamlRoot = this.Content.XamlRoot
            };

            dialog.PrimaryButtonClick += async (s, e) =>
            {
                // Siempre cancelamos el cierre automático para validar primero
                e.Cancel = true;

                // Ocultar error previo
                txtErrorInterno.Visibility = Visibility.Collapsed;
                txtErrorInterno.Text = "";

                try
                {
                    if (string.IsNullOrWhiteSpace(newUser.Text))
                    {
                        txtErrorInterno.Text = "El nombre de usuario es obligatorio.";
                        txtErrorInterno.Visibility = Visibility.Visible;
                        return;
                    }

                    string password = newPass.Password;

                    if (password.Length < 8)
                    {
                        txtErrorInterno.Text = "La contraseña debe tener al menos 8 caracteres.";
                        txtErrorInterno.Visibility = Visibility.Visible;
                        return;
                    }

                    if (!password.Any(char.IsUpper))
                    {
                        txtErrorInterno.Text = "Debe contener al menos una mayúscula.";
                        txtErrorInterno.Visibility = Visibility.Visible;
                        return;
                    }

                    if (!password.Any(char.IsLower))
                    {
                        txtErrorInterno.Text = "Debe contener al menos una minúscula.";
                        txtErrorInterno.Visibility = Visibility.Visible;
                        return;
                    }

                    if (!password.Any(char.IsDigit))
                    {
                        txtErrorInterno.Text = "Debe contener al menos un número.";
                        txtErrorInterno.Visibility = Visibility.Visible;
                        return;
                    }

                    // Todo válido — guardar y cerrar
                    GuardarNuevoUsuario(newUser.Text, password, (string)newRol.SelectedItem);

                    dialog.Hide();

                    await Task.Delay(300);
                    await MostrarMensaje("Éxito", "Usuario creado correctamente.");
                }
                catch (Exception ex)
                {
                    txtErrorInterno.Text = ex.Message;
                    txtErrorInterno.Visibility = Visibility.Visible;
                }
            };

            await dialog.ShowAsync();
        }


        // --- VALIDAR USUARIO ---
        private bool ValidarUsuario(string user)
        {
            if (string.IsNullOrWhiteSpace(user)) return false;

            // Permite letras, espacios, punto y guion
            return user.All(c =>
                char.IsLetter(c) || c == ' ' || c == '.' || c == '-');
        }

        // =====================================================
        //                   JSON / DATOS
        // =====================================================

        private string ObtenerResultadoValidacion(string user, string pass)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            // Crear archivo si no existe
            if (!File.Exists(ruta))
            {
                var listaInicial = new List<UsuarioAcceso>
                {
                    new UsuarioAcceso { Usuario = "admin", Password = "123", Rol = "Admin" }
                };

                File.WriteAllText(ruta, JsonSerializer.Serialize(listaInicial,
                    new JsonSerializerOptions { WriteIndented = true }));
            }

            try
            {
                var usuarios = JsonSerializer.Deserialize<List<UsuarioAcceso>>(File.ReadAllText(ruta));

                if (usuarios == null) return "Error al leer la base de datos.";

                var cuenta = usuarios.FirstOrDefault(u => u.Usuario == user);

                if (cuenta == null) return "El usuario no existe.";

                return (cuenta.Password == pass) ? "OK" : "Contraseña incorrecta.";
            }
            catch (Exception ex)
            {
                Debug.WriteLine(ex.Message);
                return "Error técnico.";
            }
        }

        private bool EsAdminValido(string user, string pass)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            if (!File.Exists(ruta)) return false;

            try
            {
                var usuarios = JsonSerializer.Deserialize<List<UsuarioAcceso>>(File.ReadAllText(ruta));

                return usuarios != null &&
                       usuarios.Any(u => u.Usuario == user &&
                                         u.Password == pass &&
                                         u.Rol == "Admin");
            }
            catch
            {
                return false;
            }
        }

        private void GuardarNuevoUsuario(string user, string pass, string rol)
        {
            string ruta = @"C:\AppCitas\usuarios.json";

            var lista = JsonSerializer.Deserialize<List<UsuarioAcceso>>(File.ReadAllText(ruta))
                        ?? new List<UsuarioAcceso>();

            if (string.IsNullOrWhiteSpace(user))
                throw new Exception("El usuario es obligatorio.");

            if (lista.Any(u => u.Usuario.Equals(user, StringComparison.OrdinalIgnoreCase)))
                throw new Exception("El usuario ya existe.");

            if (pass.Length < 8)
                throw new Exception("La contraseña debe tener al menos 8 caracteres.");

            if (!pass.Any(char.IsUpper))
                throw new Exception("Debe contener una mayúscula.");

            if (!pass.Any(char.IsLower))
                throw new Exception("Debe contener una minúscula.");

            if (!pass.Any(char.IsDigit))
                throw new Exception("Debe contener un número.");

            lista.Add(new UsuarioAcceso
            {
                Usuario = user,
                Password = pass,
                Rol = rol
            });

            File.WriteAllText(ruta, JsonSerializer.Serialize(lista, new JsonSerializerOptions
            {
                WriteIndented = true
            }));
        }

        private void GuardarDatosLogin(string usuario, bool recordar)
        {
            try
            {
                string ruta = @"C:\AppCitas\login.json";

                var datos = new DatosLogin
                {
                    Usuario = usuario,
                    UltimoAcceso = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"),
                    RecordarSesion = recordar
                };

                File.WriteAllText(ruta, JsonSerializer.Serialize(datos,
                    new JsonSerializerOptions { WriteIndented = true }));
            }
            catch (Exception ex)
            {
                Debug.WriteLine(ex.Message);
            }
        }

        // =====================================================
        //                    UI AUXILIAR
        // =====================================================
        private async Task MostrarMensaje(string titulo, string mensaje)
        {
            var dialog = new ContentDialog
            {
                Title = titulo,
                Content = mensaje,
                CloseButtonText = "OK",
                XamlRoot = this.Content.XamlRoot
            };

            await dialog.ShowAsync();
        }

        private async Task<(string User, string Pass)?> MostrarDialogoAdmin()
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
                XamlRoot = this.Content.XamlRoot
            };

            var result = await dialog.ShowAsync();

            return result == ContentDialogResult.Primary
                ? (userBox.Text, passBox.Password)
                : null;
        }
    }
}
