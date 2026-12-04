import { Injectable, inject } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { Observable } from 'rxjs';

interface WebpayInitResponse {
  url?: string;
  token?: string;
  urlWebpay?: string;
  token_ws?: string;
}
@Injectable({
  providedIn: 'root'
})
export class PaymentService {
  private readonly http = inject(HttpClient);
  private readonly apiUrl = '/api/payments';
  private readonly allowedHosts = new Set([
    'webpay3gint.transbank.cl',
    'webpay3g.transbank.cl'
  ]);
  initiateWebpay(
    payload: unknown
  ): Observable<WebpayInitResponse> {

    return this.http.post<WebpayInitResponse>(
      `${this.apiUrl}/initiate`,
      payload
    );
  }
  private validateWebpayUrl(value: string): URL {

    if (typeof value !== 'string' || !value.trim()) {
      throw new Error('La URL de Webpay no es válida.');
    }
    let url: URL;
    try {
      url = new URL(value);
    } catch {
      throw new Error('Formato de URL de Webpay inválido.');
    }
    if (url.protocol !== 'https:') {
      throw new Error('Webpay requiere una conexión HTTPS.');
    }
    if (!this.allowedHosts.has(url.hostname)) {
      throw new Error('Dominio de Webpay no autorizado.');
    }
    if (
      url.username ||
      url.password ||
      url.port ||
      url.search ||
      url.hash
    ) {
      throw new Error('La URL contiene parámetros no permitidos.');
    }
    if (url.pathname !== '/webpayserver/initTransaction') {
      throw new Error('Ruta de Webpay no autorizada.');
    }
    return url;
  }
  private validateToken(token: string): void {
    if (
      typeof token !== 'string' ||
      token.length !== 64 ||
      /\s/.test(token)
    ) {
      throw new Error('Token de Webpay inválido.');
    }
  }
  redirectToWebpay(url: string, token: string): void {
    const safeUrl = this.validateWebpayUrl(url);
    this.validateToken(token);
    if (typeof document === 'undefined') {
      throw new Error(
        'Webpay debe ejecutarse desde el navegador.'
      );
    }
    const form = document.createElement('form');
    form.method = 'POST';
    form.action = safeUrl.href;
    form.target = '_self';
    form.style.display = 'none';
    const tokenInput = document.createElement('input');
    tokenInput.type = 'hidden';
    tokenInput.name = 'token_ws';
    tokenInput.value = token;
    form.appendChild(tokenInput);
    document.body.appendChild(form);
    try {
      form.submit();
    } finally {
      form.remove();
    }
  }
}