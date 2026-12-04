import {
  Component,
  DestroyRef,
  OnInit,
  PLATFORM_ID,
  inject,
  signal
} from '@angular/core';
import {
  CommonModule,
  isPlatformBrowser
} from '@angular/common';
import {
  HttpClient,
  HttpErrorResponse
} from '@angular/common/http';
import { MsalService } from '@azure/msal-angular';
import {
  InteractionRequiredAuthError
} from '@azure/msal-browser';
import { of, timer } from 'rxjs';
import {
  catchError,
  exhaustMap,
  map,
  timeout
} from 'rxjs/operators';
import {
  takeUntilDestroyed
} from '@angular/core/rxjs-interop';
import { apiScopes } from '../../auth-config';
interface AuditEvent {
  topico: string;
  particion: number;
  kafka_offset: number;
  pedido_id: string;
  estado: string;
  monto: number;
  procesado_en: string;
}
interface AuditSnapshot {
  resumen: {
    eventos_total: number;
    eventos_pedidos: number;
    eventos_pagos: number;
    pagos_autorizados: number;
    monto_autorizado: number;
  };
  eventos: AuditEvent[];
  consultadoEn: string;
}
interface Partition {
  topico: string;
  grupo: string;
  estadoGrupo: string;
  particion: number;
  replicas: number;
  offsetActual: number | null;
  offsetFinal: number;
  lag: number | null;
}
interface Queue {
  nombre: string;
  disponible: boolean;
  pendientes?: number;
  consumidores?: number;
}
interface BrokersSnapshot {
  kafka: {
    disponible: boolean;
    brokers?: number;
    topicos?: number;
    grupos?: number;
    lagTotal?: number | null;
    particiones?: Partition[];
    error?: string;
  };
  rabbit: {
    colas: Queue[];
  };
  consultadoEn: string;
}
@Component({
  selector: 'app-messaging-dashboard',
  standalone: true,
  imports: [CommonModule],
  templateUrl: './messaging-dashboard.html',
  styleUrl: './messaging-dashboard.css'
})
export class MessagingDashboardComponent implements OnInit {
  private readonly msal = inject(MsalService);
  private readonly http = inject(HttpClient);
  private readonly destroyRef = inject(DestroyRef);
  private readonly platform = inject(PLATFORM_ID);
  readonly audit = signal<AuditSnapshot | null>(null);
  readonly brokers = signal<BrokersSnapshot | null>(null);
  readonly auditError = signal('');
  readonly brokerError = signal('');
  readonly authorizing = signal(false);
  private request<T>(path: string) {
    return this.http
      .get<T>(`/api/monitoreo/${path}`)
      .pipe(timeout(30000));
  }
  private message(err: unknown): string {
    if (err instanceof InteractionRequiredAuthError) {
      return 'La sesión requiere autorización. Presiona el botón Autorizar.';
    }
    if (err instanceof HttpErrorResponse) {
      switch (err.status) {
        case 0:
          return 'No fue posible conectar con el servidor.';
        case 400:
          return 'La solicitud enviada no es válida.';
        case 401:
          return 'JWT no aceptado. Verifica la sesión y los permisos de Azure AD.';
        case 403:
          return 'No tienes permisos de administrador para consultar el monitoreo.';
        case 404:
          return 'El endpoint de monitoreo no está disponible.';
        case 500:
          return 'Error interno del servidor de monitoreo.';
        case 502:
        case 503:
        case 504:
          return 'El servicio de monitoreo no está disponible temporalmente.';
        default:
          return `Error al consultar el servidor (HTTP ${err.status}).`;
      }
    }
    return 'No se pudo obtener el token o la consulta expiró.';
  }
  ngOnInit(): void {
    if (!isPlatformBrowser(this.platform)) {
      return;
    }
    timer(0, 5000)
      .pipe(
        exhaustMap(() =>
          this.request<AuditSnapshot>('auditoria').pipe(
            map(data => ({
              data,
              error: ''
            })),
            catchError(err =>
              of({
                data: null,
                error: this.message(err)
              })
            )
          )
        ),
        takeUntilDestroyed(this.destroyRef)
      )
      .subscribe(result => {
        this.audit.set(result.data);
        this.auditError.set(result.error);
      });
    timer(0, 30000)
      .pipe(
        exhaustMap(() =>
          this.request<BrokersSnapshot>('brokers').pipe(
            map(data => ({
              data,
              error: ''
            })),
            catchError(err =>
              of({
                data: null,
                error: this.message(err)
              })
            )
          )
        ),
        takeUntilDestroyed(this.destroyRef)
      )
      .subscribe(result => {
        this.brokers.set(result.data);
        this.brokerError.set(result.error);
      });
  }
  async autorizar(): Promise<void> {
    if (this.authorizing()) {
      return;
    }
    this.authorizing.set(true);
    try {
      const account = this.msal.instance.getActiveAccount();
      if (!account) {
        this.auditError.set(
          'Debes iniciar sesión antes de autorizar.'
        );
        return;
      }
      await this.msal.instance.acquireTokenPopup({
        account,
        scopes: apiScopes
      });
      this.auditError.set('');
      this.brokerError.set('');
    } catch (err) {
      this.auditError.set(this.message(err));
    } finally {
      this.authorizing.set(false);
    }
  }
}