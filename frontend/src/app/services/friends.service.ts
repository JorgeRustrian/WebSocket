import { Injectable } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { Observable } from 'rxjs';

export interface Friend {
  id: number;
  name: string;
  gender: string;
}

@Injectable({ providedIn: 'root' })
export class FriendsService {
  private api = 'http://localhost:3000';

  constructor(private http: HttpClient) {}

  getAll(): Observable<Friend[]> {
    return this.http.get<Friend[]>(`${this.api}/friends`);
  }
}
