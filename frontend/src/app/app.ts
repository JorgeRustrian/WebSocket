import { Component, OnInit, OnDestroy, ChangeDetectorRef } from '@angular/core';
import { CommonModule, DatePipe } from '@angular/common';
import { Subscription } from 'rxjs';

// Angular Material
import { MatTableModule }   from '@angular/material/table';
import { MatIconModule }    from '@angular/material/icon';
import { MatRippleModule }  from '@angular/material/core';

// Servicios
import { FriendsService, Friend } from './services/friends.service';
import { SocketService }           from './services/socket.service';

export interface DbEvent {
  table:     string;
  operation: string;
  id:        number;
  changes: {
    name:   { old: string | null; new: string | null };
    gender: { old: string | null; new: string | null };
  };
  timestamp: Date;
}

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [
    CommonModule,
    DatePipe,
    MatTableModule,
    MatIconModule,
    MatRippleModule,
  ],
  templateUrl: './app.html',
  styleUrl: './app.scss',
})
export class App implements OnInit, OnDestroy {
  friends: Friend[]  = [];
  events:  DbEvent[] = [];
  columns = ['id', 'name', 'gender'];
  lastChangedId: number | null = null;

  private sub!: Subscription;

  constructor(
    private friendsSvc: FriendsService,
    private socketSvc:  SocketService,
    private cdr:        ChangeDetectorRef,
  ) {}

  ngOnInit(): void {
    // Carga inicial de la tabla
    this.friendsSvc.getAll().subscribe({
      next: (data) => { this.friends = data; this.cdr.detectChanges(); },
      error: (err) => console.error('Error cargando friends:', err),
    });

    // Escuchar eventos en tiempo real desde el backend
    this.sub = this.socketSvc.on<DbEvent>('db_change').subscribe((payload) => {
      const event: DbEvent = { ...payload, timestamp: new Date() };
      this.events.unshift(event);
      this.lastChangedId = event.id;
      this.applyChange(event);
      this.cdr.detectChanges();

      setTimeout(() => { this.lastChangedId = null; this.cdr.detectChanges(); }, 3000);
    });
  }

  ngOnDestroy(): void {
    this.sub?.unsubscribe();
  }

  // Aplica el cambio recibido directamente en el array local
  private applyChange(ev: DbEvent): void {
    const idx = this.friends.findIndex((f) => f.id === ev.id);

    if (ev.operation === 'DELETE') {
      if (idx !== -1) this.friends.splice(idx, 1);
    } else if (ev.operation === 'INSERT') {
      this.friends.push({
        id:     ev.id,
        name:   ev.changes.name.new ?? '',
        gender: ev.changes.gender.new ?? '',
      });
    } else if (ev.operation === 'UPDATE' && idx !== -1) {
      if (ev.changes.name.new   !== null) this.friends[idx].name   = ev.changes.name.new;
      if (ev.changes.gender.new !== null) this.friends[idx].gender = ev.changes.gender.new;
    }

    // Forzar detección de cambios en la tabla
    this.friends = [...this.friends];
  }

  opIcon(op: string): string {
    return { UPDATE: 'edit', INSERT: 'add_circle', DELETE: 'delete' }[op] ?? 'info';
  }

  opClass(op: string): string {
    return { UPDATE: 'op-update', INSERT: 'op-insert', DELETE: 'op-delete' }[op] ?? '';
  }
}
