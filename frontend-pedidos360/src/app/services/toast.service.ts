import { Injectable, signal } from '@angular/core';

export type ToastTipo =
  'success' | 'error' | 'warning' | 'info';

export interface ToastConfig {
  titulo: string;
  mensaje: string;
  tipo?: ToastTipo;
  duracion?: number;
}

@Injectable({
  providedIn: 'root'
})
export class ToastService {

  private readonly estado =
    signal<ToastConfig | null>(null);

  readonly notificacion = this.estado.asReadonly();

  private temporizador?: ReturnType<typeof setTimeout>;

  mostrar(config: ToastConfig): void {

    clearTimeout(this.temporizador);

    const notificacion: ToastConfig = {
      ...config,
      tipo: config.tipo ?? 'success',
      duracion: config.duracion ?? 3000
    };

    this.estado.set(notificacion);

    this.temporizador = setTimeout(() => {
      this.cerrar();
    }, notificacion.duracion);

  }

  cerrar(): void {
    clearTimeout(this.temporizador);
    this.estado.set(null);
  }

}