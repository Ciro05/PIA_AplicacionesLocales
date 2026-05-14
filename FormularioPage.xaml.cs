using Microsoft.UI;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Media;
using Microsoft.UI.Xaml.Navigation;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace Formulario_1
{
    public sealed partial class FormularioPage : Page
    {
        private int idActual = 0;
        private bool _initialized = false;

        // =====================================================
        //  LÍMITES DE CARACTERES POR CAMPO
        // =====================================================
        private const int MAX_NOMBRE = 80;
        private const int MAX_TELEFONO = 10;
        private const int MAX_CORREO = 100;
        private const int MAX_ENFERMEDADES = 200;
        private const int MAX_CIRUGIAS = 200;
        private const int MAX_MEDICAMENTOS = 200;
        private const int MAX_ALERGIAS = 150;
        private const int MAX_MOTIVO = 500;

        // =====================================================
        //  CONSTRUCTOR
        // =====================================================
        public FormularioPage()
        {
            this.InitializeComponent();
            this.RequestedTheme = ElementTheme.Light;

            // Nacimiento: no puede ser fecha futura
            dpNacimiento.MinDate = new DateTimeOffset(new DateTime(1910, 1, 1));
            dpNacimiento.MaxDate = new DateTimeOffset(DateTime.Today);

            // Cita: no puede ser fecha pasada
            dpCita.MinDate = new DateTimeOffset(DateTime.Today);

            SuscribirEventosTexto();
            CargarDoctores();

            idActual = GenerarNuevoId();
            txtIdCita.Text = $"Folio de cita: {idActual:D3}";
            _initialized = true;
        }

        // =====================================================
        //  SUSCRIPCIÓN A EVENTOS DE TEXTO (validación en vivo)
        // =====================================================


        private void SuscribirEventosTexto()
        {
            // Teléfono: solo dígitos, sin espacios
            txtTelefono.BeforeTextChanging += (s, e) =>
            {
                // Cancela si contiene algo que no sea dígito
                if (e.NewText.Any(c => !char.IsDigit(c)))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertTelefono, "Solo se permiten números.");
                }
                else if (e.NewText.Length > MAX_TELEFONO)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertTelefono, $"Máximo {MAX_TELEFONO} dígitos.");
                }
                else
                {
                    OcultarAlerta(alertTelefono);
                }
            };

            // Nombre: sin dobles espacios, sin dígitos, límite
            txtNombre.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_NOMBRE)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertNombre, $"Máximo {MAX_NOMBRE} caracteres.");
                    return;
                }
                if (e.NewText.Any(char.IsDigit))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertNombre, "El nombre no puede contener números.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertNombre, "No se permiten espacios dobles.");
                    return;
                }

                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }
                OcultarAlerta(alertNombre);
            };




            // Correo: límite y sin dobles espacios
            txtCorreo.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_CORREO)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertCorreo, $"Máximo {MAX_CORREO} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertCorreo, "No se permiten espacios dobles.");
                    return;
                }

                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }

                OcultarAlerta(alertCorreo);
            };

            // Enfermedades
            txtenfermedades.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_ENFERMEDADES)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertEnfermedades, $"Máximo {MAX_ENFERMEDADES} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertEnfermedades, "No se permiten espacios dobles.");
                    return;
                }

                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }
                OcultarAlerta(alertEnfermedades);
            };

            // Cirugías
            txtcirugias.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_CIRUGIAS)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertCirugias, $"Máximo {MAX_CIRUGIAS} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertCirugias, "No se permiten espacios dobles.");
                    return;
                }
                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }

                OcultarAlerta(alertCirugias);
            };

            // Medicamentos
            txtMedicamentos.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_MEDICAMENTOS)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertMedicamentos, $"Máximo {MAX_MEDICAMENTOS} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertMedicamentos, "No se permiten espacios dobles.");
                    return;
                }
                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }
                OcultarAlerta(alertMedicamentos);
            };

            // Alergias
            txtAlergias.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_ALERGIAS)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertAlergias, $"Máximo {MAX_ALERGIAS} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertAlergias, "No se permiten espacios dobles.");
                    return;
                }

                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }
                OcultarAlerta(alertAlergias);
            };

            // Motivo
            txtMotivo.BeforeTextChanging += (s, e) =>
            {
                if (e.NewText.Length > MAX_MOTIVO)
                {
                    e.Cancel = true;
                    MostrarAlerta(alertMotivo, $"Máximo {MAX_MOTIVO} caracteres.");
                    return;
                }
                if (e.NewText.Contains("  "))
                {
                    e.Cancel = true;
                    MostrarAlerta(alertMotivo, "No se permiten espacios dobles.");
                    return;
                }
                if (TieneCaracteresRepetidos(e.NewText))
                {
                    e.Cancel = true;
                    return;
                }
                OcultarAlerta(alertMotivo);
            };
        }

        // =====================================================
        //  HELPERS DE ALERTA EN UI
        // =====================================================
        private static void MostrarAlerta(TextBlock alerta, string mensaje)
        {
            if (alerta == null) return;
            alerta.Text = $"⚠ {mensaje}";
            alerta.Visibility = Visibility.Visible;
        }

        private static void OcultarAlerta(TextBlock alerta)
        {
            if (alerta == null) return;
            alerta.Visibility = Visibility.Collapsed;
        }

        // =====================================================
        //  NAVEGACIÓN
        // =====================================================
        private void Reportes_Click(object sender, RoutedEventArgs e)
        {
            MainWindow mainWindow = (MainWindow)App.MainAppWindow;
            mainWindow.AppFrame.Navigate(typeof(ReportsPage));
        }

        private async void Admin_Click(object sender, RoutedEventArgs e)
        {
            await AdminService.AbrirPanelAdmin(this);
        }

        private void Logout_Click(object sender, RoutedEventArgs e)
        {
            MainWindow mainWindow = (MainWindow)App.MainAppWindow;
            mainWindow.AppFrame.Navigate(typeof(LoginPage));
        }

        // =====================================================
        //  GENERAR ID
        // =====================================================
        private int GenerarNuevoId()
        {
            string ruta = @"C:\AppCitas\citas.json";
            if (!File.Exists(ruta)) return 1;

            var citas = JsonSerializer.Deserialize<List<Cita>>(File.ReadAllText(ruta))
                        ?? new List<Cita>();

            return citas.Count == 0 ? 1 : citas.Max(c => c.Id) + 1;
        }

        // =====================================================
        //  NAVEGACIÓN A LA PÁGINA
        // =====================================================
        protected override void OnNavigatedTo(NavigationEventArgs e)
        {
            base.OnNavigatedTo(e);
            CargarDoctores();
        }

        // =====================================================
        //  CARGA DE DATOS
        // =====================================================
        public void CargarDoctores()
        {
            var usuarios = CargarUsuarios();
            cbDoctores.Items.Clear();
            cbDoctores.Items.Add(new ComboBoxItem
            {
                Content = "-- Selecciona un doctor --",
                IsEnabled = false
            });

            foreach (var u in usuarios.Where(u => u.Rol == "Doctor"))
            {
                cbDoctores.Items.Add(new ComboBoxItem { Content = u.Usuario });
            }

            cbDoctores.SelectedIndex = 0;
        }

        private List<UsuarioAcceso> CargarUsuarios()
        {
            string ruta = @"C:\AppCitas\usuarios.json";
            if (!File.Exists(ruta)) return new List<UsuarioAcceso>();

            string json = File.ReadAllText(ruta);
            return JsonSerializer.Deserialize<List<UsuarioAcceso>>(json) ?? new List<UsuarioAcceso>();
        }

        // =====================================================
        //  HORAS DISPONIBLES (deshabilitar según citas existentes)
        //  Se llama cuando cambia el doctor O la fecha de cita
        // =====================================================

        /// <summary>
        /// Todas las franjas horarias posibles en el sistema.
        /// </summary>
        private static readonly string[] TodasLasHoras = new[]
        {
            "09:00 - 10:00",
            "10:00 - 11:00",
            "11:00 - 12:00",
            "12:00 - 13:00",
            "14:00 - 15:00",
            "15:00 - 16:00",
            "16:00 - 17:00"
        };

        private void ActualizarHorasDisponibles()
        {
            if (cbDoctores == null || cbHora == null || dpCita == null)
                return;

            string doctor = (cbDoctores.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "";
            DateTime? fecha = dpCita.Date?.DateTime;

            // Guardamos la hora seleccionada antes de limpiar
            string horaAnterior = (cbHora.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "";

            cbHora.Items.Clear();
            cbHora.Items.Add(new ComboBoxItem { Content = "-- Hora --", IsEnabled = false });

            if (string.IsNullOrEmpty(doctor) || doctor == "-- Selecciona un doctor --" || !fecha.HasValue)
            {
                // Sin doctor o fecha: mostrar todas habilitadas
                foreach (var h in TodasLasHoras)
                    cbHora.Items.Add(new ComboBoxItem { Content = h });

                cbHora.SelectedIndex = 0;
                return;
            }

            var citas = CargarCitas(@"C:\AppCitas\citas.json");

            // Horas ocupadas para ese doctor en esa fecha
            var horasOcupadas = citas
                .Where(c => c.Doctor == doctor && c.FechaCita.Date == fecha.Value.Date)
                .Select(c => c.Hora)
                .ToHashSet();

            bool alguienDisponible = false;

            foreach (var h in TodasLasHoras)
            {
                bool ocupada = horasOcupadas.Contains(h);

                var item = new ComboBoxItem
                {
                    Content = ocupada ? $"{h}  ✗ Ocupado" : h,
                    IsEnabled = !ocupada,
                    // Color diferenciado: gris/rojo para ocupadas
                    Foreground = ocupada
                        ? new SolidColorBrush(Windows.UI.Color.FromArgb(255, 200, 50, 50))
                        : new SolidColorBrush(Windows.UI.Color.FromArgb(255, 0, 0, 0))
                };

                cbHora.Items.Add(item);

                if (!ocupada) alguienDisponible = true;
            }

            // Intentar restaurar la hora anterior si sigue disponible
            bool restaurada = false;
            if (!string.IsNullOrEmpty(horaAnterior))
            {
                for (int i = 1; i < cbHora.Items.Count; i++)
                {
                    var it = cbHora.Items[i] as ComboBoxItem;
                    if (it != null && it.IsEnabled && it.Content?.ToString() == horaAnterior)
                    {
                        cbHora.SelectedIndex = i;
                        restaurada = true;
                        break;
                    }
                }
            }

            if (!restaurada) cbHora.SelectedIndex = 0;

            // Si el doctor no tiene NINGUNA hora libre ese día, avisar
            if (!alguienDisponible)
            {
                MostrarAlerta(alertHora, "Este doctor no tiene horarios disponibles ese día.");
            }
            else
            {
                OcultarAlerta(alertHora);
            }
        }

        // Eventos para disparar ActualizarHorasDisponibles
        private void cbDoctores_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            ActualizarHorasDisponibles();
        }

        private void dpCita_DateChanged(CalendarDatePicker sender, CalendarDatePickerDateChangedEventArgs args)
        {
            ActualizarHorasDisponibles();
        }

        // =====================================================
        //  CHECKBOXES: ENFERMEDADES Y CIRUGÍAS
        // =====================================================
        private void chkEnfSi_Checked(object sender, RoutedEventArgs e)
        {
            txtenfermedades.Visibility = Visibility.Visible;
            chkEnfNo.IsChecked = false;
        }

        private void chkEnfSi_Unchecked(object sender, RoutedEventArgs e)
        {
            txtenfermedades.Visibility = Visibility.Collapsed;
        }

        private void chkEnfNo_Checked(object sender, RoutedEventArgs e)
        {
            txtenfermedades.Visibility = Visibility.Collapsed;
            txtenfermedades.Text = "";
            chkEnfSi.IsChecked = false;
        }

        private void chkCirSi_Checked(object sender, RoutedEventArgs e)
        {
            txtcirugias.Visibility = Visibility.Visible;
            chkCirNo.IsChecked = false;
        }

        private void chkCirSi_Unchecked(object sender, RoutedEventArgs e)
        {
            txtcirugias.Visibility = Visibility.Collapsed;
        }

        private void chkCirNo_Checked(object sender, RoutedEventArgs e)
        {
            txtcirugias.Visibility = Visibility.Collapsed;
            txtcirugias.Text = "";
            chkCirSi.IsChecked = false;
        }

        // =====================================================
        //  BOTÓN GUARDAR
        // =====================================================
        private async void btnGuardar_Click(object sender, RoutedEventArgs e)
        {
            string rutaCitas = @"C:\AppCitas\citas.json";

            if (!await ValidarFormulario()) return;

            var itemDoctor = cbDoctores.SelectedItem as ComboBoxItem;
            var itemHora = cbHora.SelectedItem as ComboBoxItem;

            string doctorSeleccionado = itemDoctor?.Content?.ToString() ?? "";
            string horaSeleccionada = itemHora?.Content?.ToString() ?? "";
            DateTime fechaCita = dpCita.Date!.Value.DateTime;

            var citas = CargarCitas(rutaCitas);
            int nuevoId = citas.Any() ? citas.Max(c => c.Id) + 1 : 1;

            bool ocupado = citas.Any(c =>
                c.Doctor == doctorSeleccionado &&
                c.FechaCita.Date == fechaCita.Date &&
                c.Hora == horaSeleccionada);

            if (ocupado)
            {
                await MostrarMensaje("Horario Ocupado", "Este doctor ya tiene una cita reservada en ese horario.");
                return;
            }

            Cita nueva = new Cita
            {
                Id = idActual,
                Doctor = doctorSeleccionado,
                FechaCita = fechaCita,
                Hora = horaSeleccionada,
                Nombre = txtNombre.Text.Trim(),
                Telefono = txtTelefono.Text.Trim(),
                FechaNacimiento = dpNacimiento.Date!.Value.DateTime,
                TieneEnfermedades = chkEnfSi.IsChecked == true,
                Enfermedades = txtenfermedades.Text.Trim(),
                TieneCirugias = chkCirSi.IsChecked == true,
                Cirugias = txtcirugias.Text.Trim(),
                Medicamentos = txtMedicamentos.Text.Trim(),
                Alergias = txtAlergias.Text.Trim(),
                Motivo = txtMotivo.Text.Trim(),
                FechaRegistro = DateTime.Now
            };

            citas.Add(nueva);
            GuardarCitas(rutaCitas, citas);

            txtIdCita.Text = $"ID: {nuevoId:D3}";
            await MostrarMensaje("¡Logrado!", "Cita guardada correctamente.");

            LimpiarFormulario();
            idActual = GenerarNuevoId();
            txtIdCita.Text = $"Folio de cita: {idActual:D3}";
        }

        // =====================================================
        //  VALIDACIONES
        // =====================================================
        private async Task<bool> ValidarFormulario()
        {
            if (cbDoctores.SelectedIndex <= 0)
            {
                await MostrarMensaje("Atención", "Debes seleccionar un doctor.");
                return false;
            }

            if (!dpCita.Date.HasValue)
            {
                await MostrarMensaje("Atención", "Debes seleccionar una fecha de cita.");
                return false;
            }

            // Aunque el CalendarDatePicker ya bloquea fechas pasadas, doble verificación
            if (dpCita.Date.Value.Date < DateTime.Today)
            {
                await MostrarMensaje("Atención", "No puedes seleccionar una fecha pasada.");
                return false;
            }

            if (cbHora.SelectedIndex == 0)
            {
                await MostrarMensaje("Atención", "Debes seleccionar una hora.");
                return false;
            }

            // Verificar que la hora elegida no esté deshabilitada (ocupada)
            var itemHoraSeleccionada = cbHora.SelectedItem as ComboBoxItem;
            if (itemHoraSeleccionada != null && !itemHoraSeleccionada.IsEnabled)
            {
                await MostrarMensaje("Atención", "La hora seleccionada ya está ocupada. Elige otra.");
                return false;
            }

            if (string.IsNullOrWhiteSpace(txtNombre.Text) || txtNombre.Text.Any(char.IsDigit))
            {
                await MostrarMensaje("Atención", "Nombre inválido. No debe contener números ni estar vacío.");
                return false;
            }

            string tel = txtTelefono.Text.Trim();
            if (tel.Length != 10 || !tel.All(char.IsDigit))
            {
                await MostrarMensaje("Atención", "El teléfono debe tener exactamente 10 dígitos numéricos.");
                return false;
            }

            string correo = txtCorreo.Text.Trim();
            if (!Regex.IsMatch(correo, @"^[^@\s]+@[^@\s]+\.[^@\s]+$"))
            {
                await MostrarMensaje("Atención", "El formato del correo electrónico no es válido.");
                return false;
            }

            if (!dpNacimiento.Date.HasValue || dpNacimiento.Date.Value.DateTime > DateTime.Today)
            {
                await MostrarMensaje("Error", "Fecha de nacimiento inválida. No puede ser una fecha futura.");
                return false;
            }

            if (chkEnfSi.IsChecked == false && chkEnfNo.IsChecked == false)
            {
                await MostrarMensaje("Atención", "Indica si el paciente tiene enfermedades crónicas.");
                return false;
            }

            if (chkCirSi.IsChecked == false && chkCirNo.IsChecked == false)
            {
                await MostrarMensaje("Atención", "Indica si el paciente ha tenido cirugías mayores.");
                return false;
            }

            if (chkEnfSi.IsChecked == true && string.IsNullOrWhiteSpace(txtenfermedades.Text))
            {
                await MostrarMensaje("Atención", "Debes especificar las enfermedades crónicas.");
                return false;
            }

            if (chkCirSi.IsChecked == true && string.IsNullOrWhiteSpace(txtcirugias.Text))
            {
                await MostrarMensaje("Atención", "Debes especificar las cirugías mayores.");
                return false;
            }

            if (string.IsNullOrWhiteSpace(txtMotivo.Text))
            {
                await MostrarMensaje("Atención", "El motivo de la consulta es obligatorio.");
                return false;
            }

            return true;
        }

        private bool TieneCaracteresRepetidos(string texto)
        {
            return Regex.IsMatch(texto, @"(.)\1{4,}");
        }



     
        public async Task<bool> ReasignarCitasDoctor(string doctorEliminado)
        {
            string rutaCitas = @"C:\AppCitas\citas.json";
            var citas = CargarCitas(rutaCitas);

            var citasDelDoctor = citas.Where(c => c.Doctor == doctorEliminado).ToList();

            if (!citasDelDoctor.Any())
            {
                // El doctor no tiene citas, no hay nada que reasignar
                return true;
            }

            // Obtener doctores disponibles (excluyendo al eliminado)
            var usuarios = CargarUsuarios();
            var doctoresDisponibles = usuarios
                .Where(u => u.Rol == "Doctor" && u.Usuario != doctorEliminado)
                .Select(u => u.Usuario)
                .ToList();

            if (!doctoresDisponibles.Any())
            {
                await MostrarMensaje("Sin doctores disponibles",
                    $"No hay otros doctores disponibles para reasignar las {citasDelDoctor.Count} cita(s) de {doctorEliminado}.");
                return false;
            }



            // Construir lista de checkboxes para seleccionar doctores destino
            var panelDoctores = new StackPanel { Spacing = 8 };
            panelDoctores.Children.Add(new TextBlock
            {
                Text = $"El doctor \"{doctorEliminado}\" tiene {citasDelDoctor.Count} cita(s) pendiente(s).\n" +
                       "Selecciona el/los doctor(es) a los que deseas transferir las citas:",
                TextWrapping = TextWrapping.Wrap,
                Margin = new Thickness(0, 0, 0, 10)
            });

            var checkboxes = new List<CheckBox>();
            foreach (var doc in doctoresDisponibles)
            {
                var cb = new CheckBox { Content = doc, Foreground = new SolidColorBrush(Colors.Black) };
                checkboxes.Add(cb);
                panelDoctores.Children.Add(cb);
            }

            var scrollWrapper = new ScrollViewer
            {
                Content = panelDoctores,
                MaxHeight = 300
            };

            var dialog = new ContentDialog
            {
                Title = "Reasignar citas",
                Content = scrollWrapper,
                PrimaryButtonText = "Reasignar",
                SecondaryButtonText = "Cancelar",
                XamlRoot = this.Content.XamlRoot
            };

            var resultado = await dialog.ShowAsync();

            if (resultado != ContentDialogResult.Primary)
                return false; // Usuario canceló

            var doctoresDestino = checkboxes
                .Where(cb => cb.IsChecked == true)
                .Select(cb => cb.Content?.ToString() ?? "")
                .Where(d => !string.IsNullOrEmpty(d))
                .ToList();

            if (!doctoresDestino.Any())
            {
                await MostrarMensaje("Atención", "Debes seleccionar al menos un doctor destino.");
                return false;
            }

            // Distribuir citas en round-robin entre los doctores seleccionados
            int idx = 0;
            foreach (var cita in citasDelDoctor)
            {
                string nuevodoctor = doctoresDestino[idx % doctoresDestino.Count];

                // Verificar que no haya conflicto de horario en el doctor destino
                bool conflicto = citas.Any(c =>
                    c.Doctor == nuevodoctor &&
                    c.FechaCita.Date == cita.FechaCita.Date &&
                    c.Hora == cita.Hora &&
                    c.Id != cita.Id);

                if (conflicto)
                {
                    // Intentar con el siguiente doctor en la lista
                    bool asignado = false;
                    for (int intento = 1; intento < doctoresDestino.Count; intento++)
                    {
                        string candidato = doctoresDestino[(idx + intento) % doctoresDestino.Count];
                        bool conflictoCandidato = citas.Any(c =>
                            c.Doctor == candidato &&
                            c.FechaCita.Date == cita.FechaCita.Date &&
                            c.Hora == cita.Hora &&
                            c.Id != cita.Id);

                        if (!conflictoCandidato)
                        {
                            cita.Doctor = candidato;
                            asignado = true;
                            break;
                        }
                    }

                    if (!asignado)
                    {
                        // No se pudo reasignar esta cita sin conflicto, se deja sin doctor
                        // como indicador para revisión manual
                        cita.Doctor = $"[SIN ASIGNAR - era {doctorEliminado}]";
                    }
                }
                else
                {
                    cita.Doctor = nuevodoctor;
                }

                idx++;
            }

            GuardarCitas(rutaCitas, citas);

            await MostrarMensaje("Reasignación completada",
                $"Las citas de {doctorEliminado} han sido reasignadas correctamente.");

            return true;
        }

        // =====================================================
        //  MÉTODOS AUXILIARES
        // =====================================================
        private List<Cita> CargarCitas(string ruta)
        {
            if (!File.Exists(ruta)) return new List<Cita>();
            string json = File.ReadAllText(ruta);
            return JsonSerializer.Deserialize<List<Cita>>(json) ?? new List<Cita>();
        }

        private void GuardarCitas(string ruta, List<Cita> citas)
        {
            var opciones = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.Create(
                    System.Text.Unicode.UnicodeRanges.All)
            };
            File.WriteAllText(ruta, JsonSerializer.Serialize(citas, opciones));
        }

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

        private void LimpiarFormulario()
        {
            cbDoctores.SelectedIndex = 0;
            cbHora.SelectedIndex = 0;

            dpCita.Date = null;
            dpNacimiento.Date = null;

            txtNombre.Text = "";
            txtTelefono.Text = "";
            txtCorreo.Text = "";
            txtenfermedades.Text = "";
            txtcirugias.Text = "";
            txtMedicamentos.Text = "";
            txtAlergias.Text = "";
            txtMotivo.Text = "";

            chkEnfSi.IsChecked = false;
            chkEnfNo.IsChecked = false;
            chkCirSi.IsChecked = false;
            chkCirNo.IsChecked = false;

            txtenfermedades.Visibility = Visibility.Collapsed;
            txtcirugias.Visibility = Visibility.Collapsed;

            // Limpiar alertas
            OcultarAlerta(alertNombre);
            OcultarAlerta(alertTelefono);
            OcultarAlerta(alertCorreo);
            OcultarAlerta(alertEnfermedades);
            OcultarAlerta(alertCirugias);
            OcultarAlerta(alertMedicamentos);
            OcultarAlerta(alertAlergias);
            OcultarAlerta(alertMotivo);
            OcultarAlerta(alertHora);

            txtIdCita.Text = "ID: ---";
        }

        private static void GuardarDatosLogin(string usuario, bool recordar)
        {
            try
            {
                string rutaLogin = @"C:\AppCitas\login.json";
                var datos = new DatosLogin
                {
                    Usuario = usuario,
                    UltimoAcceso = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"),
                    RecordarSesion = recordar
                };
                var opciones = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.Create(
                        System.Text.Unicode.UnicodeRanges.All)
                };
                File.WriteAllText(rutaLogin, JsonSerializer.Serialize(datos, opciones));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Error al guardar login: " + ex.Message);
            }
        }
    }
}
