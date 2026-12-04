import { ComponentFixture, TestBed } from '@angular/core/testing';
import { provideHttpClient } from '@angular/common/http';
import { provideHttpClientTesting } from '@angular/common/http/testing';
import { MsalService } from '@azure/msal-angular';
import { AccountInfo } from '@azure/msal-browser';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { of } from 'rxjs';

import { CustomerViewComponent } from './customer-view';
import { OrdersService } from '../../services/orders.service';

describe('CustomerViewComponent', () => {

  let fixture: ComponentFixture<CustomerViewComponent>;
  let component: CustomerViewComponent;
  let activeAccount: AccountInfo | null;

  const ordersMock = {
    getOrders: vi.fn(() => of([])),
    getProducts: vi.fn(() => of([]))
  };

  const msalMock = {
    instance: {
      getActiveAccount: vi.fn(() => activeAccount)
    }
  };

  beforeEach(async () => {

    vi.clearAllMocks();

    activeAccount = null;

    await TestBed.configureTestingModule({
      imports: [CustomerViewComponent],

      providers: [
        provideHttpClient(),
        provideHttpClientTesting(),

        {
          provide: MsalService,
          useValue: msalMock
        },

        {
          provide: OrdersService,
          useValue: ordersMock
        }
      ]
    }).compileComponents();

    fixture = TestBed.createComponent(CustomerViewComponent);
    component = fixture.componentInstance;
  });

  it('debe crear el componente', () => {

    fixture.detectChanges();

    expect(component).toBeTruthy();
  });

  it('debe iniciar con el carrito vacío', () => {

    fixture.detectChanges();

    expect(component.cart()).toEqual([]);
    expect(component.totalItemsCount()).toBe(0);
    expect(component.totalAmount()).toBe(0);
  });

  it('debe impedir consultas sin sesión activa', () => {

    fixture.detectChanges();

    expect(component.errorMessage()).toContain(
      'No existe una sesión activa'
    );

    expect(ordersMock.getProducts).not.toHaveBeenCalled();
    expect(ordersMock.getOrders).not.toHaveBeenCalled();
  });

  it('debe cargar los datos con una sesión activa', () => {

    activeAccount = {
      homeAccountId: 'customer-test-home',
      localAccountId: 'customer-test-local',
      tenantId: 'test-tenant',
      environment: 'login.microsoftonline.com',
      username: 'cliente@example.com',
      name: 'Cliente de prueba',
      idTokenClaims: {
        roles: ['Cliente']
      }
    };

    fixture.detectChanges();

    expect(ordersMock.getProducts).toHaveBeenCalled();
    expect(ordersMock.getOrders).toHaveBeenCalled();
  });
});