import { ComponentFixture, TestBed } from '@angular/core/testing';
import { provideHttpClient } from '@angular/common/http';
import { provideHttpClientTesting } from '@angular/common/http/testing';
import { MsalService, MsalBroadcastService } from '@azure/msal-angular';
import { AccountInfo, InteractionStatus } from '@azure/msal-browser';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { of } from 'rxjs';

import { App } from './app';
import { OrdersService } from './services/orders.service';

describe('App', () => {

  let fixture: ComponentFixture<App>;
  let component: App;
  let activeAccount: AccountInfo | null;

  const ordersMock = {
    getOrders: vi.fn(() => of([])),
    getProducts: vi.fn(() => of([]))
  };

  const msalMock = {
    instance: {
      initialize: vi.fn(async () => undefined),

      getActiveAccount: vi.fn(() => activeAccount),

      getAllAccounts: vi.fn(() =>
        activeAccount ? [activeAccount] : []
      ),

      setActiveAccount: vi.fn((account: AccountInfo | null) => {
        activeAccount = account;
      })
    },

    handleRedirectObservable: vi.fn(() => of(null)),
    loginRedirect: vi.fn(() => of(undefined)),
    logoutRedirect: vi.fn(() => of(undefined))
  };

  function createAccount(roles: string[]): AccountInfo {

    return {
      homeAccountId: 'test-home-account',
      localAccountId: 'test-local-account',
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: 'usuario@example.com',
      name: 'Usuario de prueba',
      idTokenClaims: {
        roles
      }
    };
  }

  beforeEach(async () => {

    vi.clearAllMocks();
    activeAccount = null;

    await TestBed.configureTestingModule({
      imports: [App],

      providers: [
        provideHttpClient(),
        provideHttpClientTesting(),

        {
          provide: MsalService,
          useValue: msalMock
        },

        {
          provide: MsalBroadcastService,
          useValue: {
            inProgress$: of(InteractionStatus.None)
          }
        },

        {
          provide: OrdersService,
          useValue: ordersMock
        }
      ]
    }).compileComponents();

    fixture = TestBed.createComponent(App);
    component = fixture.componentInstance;
  });

  async function initializeApp(): Promise<void> {

    fixture.detectChanges();

    await fixture.whenStable();

    await vi.waitFor(() => {
      expect(
        msalMock.instance.getAllAccounts
      ).toHaveBeenCalled();
    });

    fixture.detectChanges();
  }

  it('debe crear la aplicación', async () => {

    await initializeApp();

    expect(component).toBeTruthy();
  });

  it('no debe consultar pedidos sin sesión activa', async () => {

    await initializeApp();

    expect(component.isLoggedIn).toBe(false);
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);

    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  it('debe reconocer el rol Admin', async () => {

    activeAccount = createAccount(['Admin']);

    await initializeApp();

    expect(component.isLoggedIn).toBe(true);
    expect(component.userRole).toBe('Admin');
    expect(component.isAdmin).toBe(true);
    expect(component.canManageOrders).toBe(true);

    expect(ordersMock.getOrders).toHaveBeenCalled();
  });

  it('debe limitar los permisos del Operador', async () => {

    activeAccount = createAccount(['Operador']);

    await initializeApp();

    expect(component.userRole).toBe('Operador');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(true);

    component.setTab('catalog');

    expect(component.activeTab).toBe('orders');

    component.setTab('reports');

    expect(component.activeTab).toBe('orders');
  });

  it('debe reconocer el rol Cliente', async () => {

    activeAccount = createAccount(['Cliente']);

    await initializeApp();

    expect(component.userRole).toBe('Cliente');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);
    expect(component.activeTab).toBe('store');
  });

  it('debe restringir cuentas sin roles autorizados', async () => {

    activeAccount = createAccount([]);

    await initializeApp();

    expect(component.userRole).toBe('Sin rol');
    expect(component.isAdmin).toBe(false);
    expect(component.canManageOrders).toBe(false);

    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });
});
